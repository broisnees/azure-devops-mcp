// ─── Microsoft Graph client (Teams) ──────────────────────────────────────────
// Docs: https://learn.microsoft.com/en-us/graph/api/resources/teams-api-overview
// Endpoints and upload flow adapted from floriscornel/teams-mcp (MIT), see
// THIRD_PARTY_NOTICES.md. Tokens come from the same sign-in as Azure DevOps.

import { readFile } from "node:fs/promises";
import { basename } from "node:path";
import type { AuthSession } from "./auth.ts";
import { Cache, TTL } from "./cache.ts";
import { MAX_RETRIES, NetworkError, retryDelay, send as http, sleep } from "./http.ts";

const GRAPH = "https://graph.microsoft.com/v1.0";
const MAX_PAGES = 20;
const PAGE = 50; // Graph's ceiling for message lists
const UPLOAD_TIMEOUT_MS = 5 * 60_000;
const USER_FIELDS = "$select=id,displayName,userPrincipalName,mail,jobTitle,department,officeLocation";

// ── Types (only the fields the tools read) ────────────────────────────────────

export interface GraphUser {
  id: string;
  displayName?: string | null;
  userPrincipalName?: string | null;
  mail?: string | null;
  jobTitle?: string | null;
  department?: string | null;
  officeLocation?: string | null;
}

export interface Member {
  id: string;
  displayName?: string | null;
  email?: string | null;
  userId?: string | null;
  roles?: string[];
}

export interface Chat {
  id: string;
  topic?: string | null;
  chatType: string;
  members?: Member[];
  lastMessagePreview?: { createdDateTime?: string; body?: { content?: string } } | null;
}

export interface MsTeam { id: string; displayName: string; description?: string | null; isArchived?: boolean }
export interface Channel { id: string; displayName: string; description?: string | null; membershipType?: string }

export interface MessageMention {
  id?: number;
  mentionText?: string;
  mentioned?: { user?: { id?: string } | null } | null;
}

export interface Message {
  id: string;
  subject?: string | null;
  importance?: string;
  messageType?: string;
  createdDateTime?: string;
  lastEditedDateTime?: string | null;
  deletedDateTime?: string | null;
  from?: {
    user?: { id?: string; displayName?: string | null } | null;
    application?: { displayName?: string | null } | null;
  } | null;
  body?: { content?: string | null; contentType?: string };
  webUrl?: string | null;
  attachments?: Array<{ id?: string; name?: string | null; contentType?: string; contentUrl?: string | null }>;
  mentions?: MessageMention[];
  reactions?: Array<{ reactionType: string }>;
}

export interface SearchHit {
  summary?: string;
  resource: Message & {
    chatId?: string;
    channelIdentity?: { teamId?: string; channelId?: string };
    webLink?: string;
  };
}

export interface OutgoingMessage {
  body?: { contentType: "html" | "text"; content: string };
  importance?: string;
  mentions?: Array<{ id: number; mentionText: string; mentioned: { user: { id: string } } }>;
  attachments?: Array<{ id: string; contentType: string; contentUrl: string; name: string }>;
  hostedContents?: Array<{ "@microsoft.graph.temporaryId": string; contentBytes: string; contentType: string }>;
}

/** Where a message lives: a chat, or a channel in a team. */
export type Conversation =
  | { chatId: string }
  | { teamId: string; channelId: string };

export class GraphError extends Error {
  constructor(readonly status: number, message: string) { super(message); }
}

interface Page<T> { value: T[]; "@odata.nextLink"?: string }

const enc = encodeURIComponent;
const odata = (s: string) => s.replace(/'/g, "''");

const conversationPath = (c: Conversation) =>
  "chatId" in c
    ? `/chats/${enc(c.chatId)}/messages`
    : `/teams/${enc(c.teamId)}/channels/${enc(c.channelId)}/messages`;

/** Path of a message, or of a reply when `parentId` names the channel post it sits under. */
const messagePath = (c: Conversation, id: string, parentId?: string) =>
  parentId && !("chatId" in c)
    ? `${conversationPath(c)}/${enc(parentId)}/replies/${enc(id)}`
    : `${conversationPath(c)}/${enc(id)}`;

// ═════════════════════════════════════════════════════════════════════════════
// Client
// ═════════════════════════════════════════════════════════════════════════════

export class GraphClient {
  private readonly cache = new Cache();

  constructor(readonly session: AuthSession) {}

  /** Forget everything after a new sign-in. */
  reset(): void { this.cache.invalidate(); }

  // ── HTTP ───────────────────────────────────────────────────────────────────

  private async request(
    method: string,
    path: string,
    opts: { json?: unknown; bytes?: Uint8Array<ArrayBuffer>; contentType?: string } = {},
  ): Promise<Response> {
    const url = path.startsWith("https://") ? path : `${GRAPH}${path}`;
    if (!url.startsWith("https://graph.microsoft.com/")) throw new Error(`Refusing to send a Graph token to ${url}`);

    const isRead = method === "GET" || path === "/search/query";
    let token = await this.session.graphToken();
    let renewed = false;
    for (let attempt = 0; ; attempt++) {
      let res: Response | undefined;
      try {
        res = await http(url, {
          method,
          headers: {
            Authorization: `Bearer ${token}`,
            ...(opts.json !== undefined ? { "Content-Type": "application/json" } : {}),
            ...(opts.bytes ? { "Content-Type": opts.contentType ?? "application/octet-stream" } : {}),
          },
          body: opts.json !== undefined ? JSON.stringify(opts.json) : opts.bytes,
        }, isRead, opts.bytes ? UPLOAD_TIMEOUT_MS : undefined);
      } catch (e) {
        // A POST may have gone through before the connection dropped. Retrying it could
        // send the same message twice, so only reads are repeated.
        if (!isRead || attempt >= MAX_RETRIES || (e as NetworkError).timedOut) throw e;
      }
      if (res?.status === 401 && !renewed) {
        renewed = true;
        token = await this.session.graphToken(true);
        attempt--;
        continue;
      }
      // 429 means Graph did not process the request, so any method can be repeated
      const retryable = !res || res.status === 429 || (isRead && [502, 503, 504].includes(res.status));
      const wait = retryable && attempt < MAX_RETRIES ? retryDelay(res, attempt) : undefined;
      if (wait !== undefined) { await sleep(wait); continue; }
      if (!res) throw new Error("unreachable"); // a dropped read either waited or threw above
      if (!res.ok) {
        const body = await res.text();
        let detail = body.slice(0, 300);
        try {
          const err = (JSON.parse(body) as { error?: { code?: string; message?: string } }).error;
          if (err) detail = `${err.code ?? ""} ${err.message ?? ""}`.trim();
        } catch { /* not JSON */ }
        throw new GraphError(res.status, `${method} ${url.slice(GRAPH.length).split("?")[0]} → ${res.status}: ${detail}`);
      }
      return res;
    }
  }

  private async get<T>(path: string): Promise<T> {
    return (await this.request("GET", path)).json() as Promise<T>;
  }

  private async send<T>(method: "POST" | "PATCH", path: string, json: unknown): Promise<T | undefined> {
    const text = await (await this.request(method, path, { json })).text();
    return text ? (JSON.parse(text) as T) : undefined;
  }

  /** Follow @odata.nextLink until `done` says stop or the pages run out. */
  private async pages<T>(path: string, done: (all: T[]) => boolean): Promise<{ items: T[]; more: boolean }> {
    const items: T[] = [];
    let next: string | undefined = path;
    for (let i = 0; next && i < MAX_PAGES; i++) {
      const page: Page<T> = await this.get<Page<T>>(next);
      items.push(...page.value);
      next = page["@odata.nextLink"];
      if (done(items)) break;
    }
    return { items, more: Boolean(next) };
  }

  // ── People ─────────────────────────────────────────────────────────────────

  getMe(): Promise<GraphUser> {
    return this.cache.getOrFetch("me", TTL.STABLE, () => this.get<GraphUser>(`/me?${USER_FIELDS}`));
  }

  /** Look up a person by ID, sign-in name, or mail address (the last two can differ). */
  getUser(idOrEmail: string): Promise<GraphUser> {
    return this.cache.getOrFetch(`user:${idOrEmail.toLowerCase()}`, TTL.STABLE, async () => {
      try {
        return await this.get<GraphUser>(`/users/${enc(idOrEmail)}?${USER_FIELDS}`);
      } catch (e) {
        if (!(e instanceof GraphError && e.status === 404 && idOrEmail.includes("@"))) throw e;
        const filter = enc(`mail eq '${odata(idOrEmail)}'`);
        const { value } = await this.get<Page<GraphUser>>(`/users?$filter=${filter}&$top=2&${USER_FIELDS}`);
        if (value.length > 1) throw new Error(`Several accounts use ${idOrEmail}: ${value.map((u) => u.id).join(", ")}. Pass the user ID`);
        if (!value[0]) throw new Error(`No one in this organization has the address ${idOrEmail}`);
        return value[0];
      }
    });
  }

  /**
   * The one person `who` means, for anything that reaches them. A name only counts when it is
   * someone's whole display name and nobody else has it: a message to the wrong person can't be
   * taken back, so everything else is an error that lists who it could be.
   */
  async findPerson(who: string): Promise<GraphUser> {
    const name = who.trim().replace(/\s+/g, " ");
    if (name.toLowerCase() === "me") return this.getMe();
    if (name.includes("@") || /^[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i.test(name)) return this.getUser(name);
    const found = await this.searchUsers(name, 25);
    const exact = found.filter((u) => u.displayName?.trim().replace(/\s+/g, " ").toLowerCase() === name.toLowerCase());
    if (exact.length === 1) return exact[0]!;
    const list = (exact.length ? exact : found).map((u) => `  ${u.displayName} <${u.mail ?? u.userPrincipalName ?? u.id}>${u.jobTitle ? ` ${u.jobTitle}` : ""}`);
    if (!list.length) throw new Error(`No one's name starts with "${name}". Try the email, or teams_search_users`);
    throw new Error(`${exact.length ? `${exact.length} people are called` : "No exact match for"} "${name}". Nothing was sent. Use the email of the right person:\n${list.join("\n")}`);
  }

  async searchUsers(query: string, top: number): Promise<GraphUser[]> {
    const q = odata(query);
    const filter = ["displayName", "surname", "mail", "userPrincipalName"]
      .map((f) => `startswith(${f},'${q}')`)
      .join(" or ");
    return (await this.get<Page<GraphUser>>(`/users?$filter=${enc(filter)}&$top=${top}&${USER_FIELDS}`)).value;
  }

  // ── Teams, channels, chats ─────────────────────────────────────────────────

  async listTeams(): Promise<MsTeam[]> {
    return this.cache.getOrFetch("teams", TTL.SPRINT, async () => (await this.pages<MsTeam>("/me/joinedTeams", () => false)).items);
  }

  async listChannels(teamId: string): Promise<Channel[]> {
    return this.cache.getOrFetch(`channels:${teamId}`, TTL.SPRINT, async () =>
      (await this.pages<Channel>(`/teams/${enc(teamId)}/channels`, () => false)).items);
  }

  /** Who or what a message goes to, in words. Undefined when it can't be read: only for display. */
  async describe(where: Conversation): Promise<string | undefined> {
    try {
      return await this.cache.getOrFetch(`label:${JSON.stringify(where)}`, TTL.SPRINT, async () => {
        if ("chatId" in where) {
          const [chat, me] = await Promise.all([this.get<Chat>(`/chats/${enc(where.chatId)}?$expand=members`), this.getMe()]);
          const others = (chat.members ?? []).filter((m) => m.userId !== me.id).map((m) => `${m.displayName ?? "?"}${m.email ? ` <${m.email}>` : ""}`);
          return chat.topic ? `"${chat.topic}" (${others.length + 1} people)` : others.join(", ") || "myself";
        }
        const team = `/teams/${enc(where.teamId)}`;
        const [t, c] = await Promise.all([
          this.get<MsTeam>(`${team}?$select=displayName`), this.get<Channel>(`${team}/channels/${enc(where.channelId)}?$select=displayName`),
        ]);
        return `${c.displayName} in ${t.displayName}`;
      });
    } catch { return undefined; }
  }

  async listMembers(where: { chatId: string } | { teamId: string }): Promise<Member[]> {
    const base = "chatId" in where ? `/chats/${enc(where.chatId)}` : `/teams/${enc(where.teamId)}`;
    return (await this.pages<Member>(`${base}/members`, () => false)).items;
  }

  /** Most recently active chats first, optionally only those matching `keep`. */
  async listChats(limit: number, keep: (c: Chat) => boolean): Promise<{ items: Chat[]; more: boolean }> {
    const order = enc("lastMessagePreview/createdDateTime desc");
    const { items, more } = await this.pages<Chat>(
      `/me/chats?$expand=members,lastMessagePreview&$orderby=${order}&$top=${PAGE}`,
      (all) => all.filter(keep).length >= limit,
    );
    const kept = items.filter(keep);
    return { items: kept.slice(0, limit), more: more || kept.length > limit };
  }

  /** My 1:1 chat with someone. Teams returns the existing one, and shows a new one only once used. */
  async directChat(userId: string): Promise<string> {
    if (userId === (await this.getMe()).id) return "48:notes"; // the chat with myself
    return this.cache.getOrFetch(`direct:${userId}`, TTL.STABLE, async () => (await this.createChat([userId])).id);
  }

  /** One other person gives the existing 1:1 chat if there is one. More make a group. */
  async createChat(userIds: string[], topic?: string): Promise<Chat> {
    const me = await this.getMe();
    const oneOnOne = userIds.length === 1;
    const chat = await this.send<Chat>("POST", "/chats", {
      chatType: oneOnOne ? "oneOnOne" : "group",
      ...(topic && !oneOnOne ? { topic } : {}),
      members: [me.id, ...userIds].map(memberBody),
    });
    return chat!;
  }

  async addChatMember(chatId: string, userId: string): Promise<void> {
    await this.send("POST", `/chats/${enc(chatId)}/members`, memberBody(userId));
    this.cache.invalidate("label");
  }
}
