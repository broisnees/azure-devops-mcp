// ─── Teams tool definitions & handlers ───────────────────────────────────────
// Tool set based on floriscornel/teams-mcp (MIT), see THIRD_PARTY_NOTICES.md.
// Chats and channels share one tool per action, so `chatId` or `teamId` + `channelId`
// picks the target. The teams_ prefix keeps them apart from Azure DevOps teams.

import { readFile, writeFile } from "node:fs/promises";
import { basename, extname, resolve } from "node:path";
import type { Tool, CallToolResult } from "@modelcontextprotocol/sdk/types.js";
import { missingTeamsScopes, type AuthSession } from "./auth.ts";
import {
  GraphError,
  type Chat,
  type Conversation,
  type GraphClient,
  type GraphUser,
  type Member,
  type Message,
  type OutgoingMessage,
} from "./graph.ts";
import { sleep } from "./http.ts";
import { ok, sniff, type Args } from "./tool.ts";
import { isTeamsLink, parseTeamsLink } from "./teams-link.ts";
import { hostedContentIds, toMarkdown, toTeamsHtml, type Mention } from "./teams-format.ts";

const opt = <T>(a: Args, k: string): T | undefined => (a[k] != null && a[k] !== "" ? (a[k] as T) : undefined);

function need(a: Args, k: string): string {
  const v = opt<string>(a, k);
  if (v === undefined) throw new Error(`${k} is required`);
  return String(v);
}

function clamp(n: number | undefined, fallback: number, max: number): number {
  return Math.min(max, Math.max(1, Math.floor(n ?? fallback)));
}

function date(a: Args, k: string): Date | undefined {
  const v = opt<string>(a, k);
  if (v === undefined) return undefined;
  const d = new Date(v);
  if (Number.isNaN(d.getTime())) throw new Error(`${k} is not a valid ISO date: ${v}`);
  return d;
}

/** Swap a Teams link, in `link` or pasted where an ID goes, for the IDs inside it. */
function expandLink(a: Args): Args {
  const key = ["link", "chatId", "channelId", "teamId", "messageId", "parentId", "to"].find((k) => isTeamsLink(a[k]));
  if (!key) {
    if (opt(a, "link")) parseTeamsLink(String(a["link"])); // throws, saying what a link looks like
    return a;
  }
  const { [key]: link, ...rest } = a;
  const { users, ...ids } = parseTeamsLink(link as string);
  if (!users) return { ...rest, ...ids };
  if (users.length > 1) throw new Error(`This link names ${users.length} people. Open a group with teams_create_chat, users: ${users.join(", ")}`);
  return { ...rest, to: users[0] };
}

function conversation(a: Args): Conversation {
  const chatId = opt<string>(a, "chatId");
  const teamId = opt<string>(a, "teamId");
  const channelId = opt<string>(a, "channelId");
  if (chatId && (teamId || channelId)) throw new Error("Pass chatId, or teamId + channelId, not both");
  if (chatId) return { chatId };
  if (teamId && channelId) return { teamId, channelId };
  throw new Error("Pass a Teams link, chatId for a chat, or teamId + channelId for a channel");
}

/** Channel posts have threads. Chats don't, so a parentId there is a mistake worth naming. */
function parent(a: Args, where: Conversation): string | undefined {
  const parentId = opt<string>(a, "parentId");
  if (parentId && "chatId" in where) throw new Error("parentId is only for channel threads. Chats have no replies.");
  return parentId;
}

/** Where a new message goes. A link to a post or reply means its thread. */
async function destination(graph: GraphClient, a: Args) {
  const to = opt<string>(a, "to");
  if (to) {
    if (opt(a, "chatId") || opt(a, "teamId") || opt(a, "channelId") || opt(a, "parentId")) throw new Error("Pass to for a person, or a link or IDs for a chat or channel, not both");
    const u = await graph.findPerson(to);
    const where: Conversation = { chatId: await graph.directChat(u.id) };
    return { where, under: undefined, label: Promise.resolve(`${u.displayName ?? to} <${u.mail ?? u.userPrincipalName ?? u.id}>`) };
  }
  const where = conversation(a);
  const under = "chatId" in where ? parent(a, where) : opt<string>(a, "parentId") ?? opt<string>(a, "messageId");
  return { where, under, label: graph.describe(where) };
}

/** Say who got it, so a wrong target is noticed at once. */
async function sentTo(what: string, d: { under?: string; label: Promise<string | undefined> }, sent: Message): Promise<CallToolResult> {
  // The message is out: a slow name lookup must not make it look like it failed
  const label = await Promise.race([d.label, sleep(2000)]);
  return ok(`${what} sent${d.under ? " in the thread" : ""}${label ? ` to ${label}` : ""}. id: ${sent.id}${sent.webUrl ? `\n${sent.webUrl}` : ""}`);
}

function fail(e: unknown, session: AuthSession): CallToolResult {
  let text = `Error: ${e instanceof Error ? e.message : String(e)}`;
  if (e instanceof GraphError && e.status === 403) {
    const missing = missingTeamsScopes(session.teamsScopes, session.readOnly);
    text += missing.length
      ? `\n\nHint: these Graph permissions were not granted at sign-in: ${missing.join(", ")}. Add them to the existing app in the Azure portal, grant admin consent, then call sign_in`
      : "\n\nHint: the signed-in account can't do this here (not a member, or not the message's author).";
  } else if (e instanceof GraphError && e.status === 404) {
    text += "\n\nHint: not found. Check the ID, and pass parentId if the message is a channel reply.";
  }
  return { content: [{ type: "text", text }], isError: true };
}

// ═════════════════════════════════════════════════════════════════════════════
// Formatting
// ═════════════════════════════════════════════════════════════════════════════

const when = (iso?: string | null) => (iso ? `${iso.slice(0, 16).replace("T", " ")}Z` : "?");
const indent = (text: string) => text.replace(/^/gm, "  ");
const person = (u: GraphUser) =>
  [u.displayName ?? "(no name)", u.mail ?? u.userPrincipalName, u.jobTitle, u.department, u.officeLocation, `id: ${u.id}`]
    .filter(Boolean).join(" · ");
const member = (m: Member) =>
  [m.displayName ?? "(no name)", m.email, m.roles?.includes("owner") ? "owner" : null, m.userId ? `userId: ${m.userId}` : null]
    .filter(Boolean).join(" · ");

function fmtChat(c: Chat): string {
  const names = (c.members ?? []).map((m) => m.displayName).filter(Boolean).join(", ");
  const last = c.lastMessagePreview;
  const preview = toMarkdown(last?.body?.content).replace(/\s+/g, " ").slice(0, 100);
  return [
    `[${c.chatType}] ${c.topic || names || "(no topic)"}`,
    c.topic && names ? `  Members: ${names}` : "",
    last ? `  Last: ${when(last.createdDateTime)}${preview ? ` ${preview}` : ""}` : "",
    `  chatId: ${c.id}`,
  ].filter(Boolean).join("\n");
}

function fmtMessage(m: Message, raw: boolean): string {
  const from = m.from?.user?.displayName ?? m.from?.application?.displayName ?? "(system)";
  const flags = [
    m.importance && m.importance !== "normal" ? m.importance : null,
    m.lastEditedDateTime ? "edited" : null,
  ].filter(Boolean);
  const body = m.deletedDateTime ? "(deleted)" : raw ? (m.body?.content ?? "") : toMarkdown(m.body?.content, m.mentions);
  const files = (m.attachments ?? [])
    .filter((a) => a.name || a.contentUrl)
    .map((a) => `  Attachment: ${a.name ?? a.contentType ?? "file"}${a.contentUrl ? ` ${a.contentUrl}` : ""}`);
  const tally = new Map<string, number>();
  for (const r of m.reactions ?? []) tally.set(r.reactionType, (tally.get(r.reactionType) ?? 0) + 1);
  return [
    `${when(m.createdDateTime)} ${from}${flags.length ? ` (${flags.join(", ")})` : ""} · id: ${m.id}`,
    m.subject ? `  Subject: ${m.subject}` : "",
    body ? indent(body) : "",
    ...files,
    tally.size ? `  Reactions: ${[...tally].map(([r, n]) => (n > 1 ? `${r} ${n}` : r)).join(", ")}` : "",
  ].filter(Boolean).join("\n");
}

// ═════════════════════════════════════════════════════════════════════════════
// Outgoing messages
// ═════════════════════════════════════════════════════════════════════════════

async function loadImage(source: string): Promise<{ bytes: Uint8Array; type: string }> {
  let bytes: Uint8Array;
  if (/^https?:\/\//i.test(source)) {
    const res = await fetch(source);
    if (!res.ok) throw new Error(`Could not download image ${source}: ${res.status}`);
    bytes = new Uint8Array(await res.arrayBuffer());
  } else {
    bytes = await readFile(source);
  }
  const { type } = sniff(bytes);
  if (!type.startsWith("image/")) throw new Error(`Not a PNG, JPEG, GIF, WebP or BMP image: ${source}`);
  return { bytes, type };
}

async function compose(graph: GraphClient, a: Args, text: string): Promise<OutgoingMessage> {
  const asked = opt<Array<{ mention: string; userId: string }>>(a, "mentions") ?? [];
  const people: Mention[] = await Promise.all(asked.map(async (m) => {
    const u = await graph.findPerson(m.userId);
    return { mention: m.mention, userId: u.id, displayName: u.displayName ?? m.mention };
  }));
  const { content, mentions } = toTeamsHtml(text, opt<"markdown" | "text">(a, "format") ?? "markdown", people);
  const importance = opt<string>(a, "importance");
  return {
    body: { contentType: "html", content },
    ...(mentions.length ? { mentions } : {}),
    ...(importance ? { importance } : {}),
  };
}

// ═════════════════════════════════════════════════════════════════════════════
// Tools
// ═════════════════════════════════════════════════════════════════════════════

const link = { type: "string", description: "Teams link to the channel, post, reply or chat. Replaces the IDs" } as const;
const target = {
  link,
  chatId: { type: "string", description: "For a chat" },
  teamId: { type: "string", description: "For a channel, with channelId" },
  channelId: { type: "string" },
} as const;
const to = { type: "string", description: "Send to this person: email, or exact full name. Uses our 1:1 chat" } as const;
const parentId = { type: "string", description: "Channel post the reply sits under" } as const;
const outgoing = {
  format: { type: "string", enum: ["markdown", "text"], description: "Default markdown" },
  importance: { type: "string", enum: ["normal", "high", "urgent"] },
  mentions: {
    type: "array",
    description: "People to notify. Each @mention must also appear in message.",
    items: {
      type: "object",
      properties: {
        mention: { type: "string", description: "Text after the @, e.g. john.doe" },
        userId: { type: "string", description: "Email, user ID, or exact full name" },
      },
      required: ["mention", "userId"],
    },
  },
} as const;
const raw = { type: "boolean", description: "Return original HTML instead of Markdown" } as const;

const READ_TOOLS: Tool[] = [
  {
    name: "teams_list_chats",
    description: "Microsoft Teams chats (1:1, group, meeting), most recently active first. Filter by person or topic.",
    inputSchema: {
      type: "object",
      properties: {
        query: { type: "string", description: "Match topic, member name or email" },
        top: { type: "number", description: "Default 15, max 50" },
      },
    },
  },
  {
    name: "teams_list_teams",
    description: "Microsoft Teams teams I belong to. Not Azure DevOps teams.",
    inputSchema: { type: "object", properties: {} },
  },
  {
    name: "teams_list_channels",
    description: "Channels in a Microsoft Teams team. Pass teamId or link.",
    inputSchema: { type: "object", properties: { link, teamId: { type: "string" } } },
  },
  {
    name: "teams_list_members",
    description: "Members of a Microsoft Teams team or chat. Pass link, teamId or chatId.",
    inputSchema: { type: "object", properties: { link, teamId: { type: "string" }, chatId: { type: "string" } } },
  },
  {
    name: "teams_get_messages",
    description: "Read messages in a chat or channel, newest first. A link to a post, or parentId, reads that thread.",
    inputSchema: {
      type: "object",
      properties: {
        ...target,
        parentId,
        top: { type: "number", description: "Default 20, max 200" },
        since: { type: "string", description: "ISO date/time, inclusive" },
        until: { type: "string", description: "ISO date/time, exclusive. Use to page back." },
        fromUser: { type: "string", description: "Only this sender: email, user ID or exact full name" },
        raw,
      },
    },
  },
  {
    name: "teams_search_messages",
    description:
      'Search all my Teams chats and channels. KQL works: from:bob, to:bob, IsMentioned:true, IsRead:false, hasAttachment:true, sent>=2025-01-31, "exact phrase".',
    inputSchema: {
      type: "object",
      properties: {
        query: { type: "string" },
        top: { type: "number", description: "Default 15, max 100" },
        skip: { type: "number" },
        ranked: { type: "boolean", description: "Best matches first. Default true" },
        raw,
      },
      required: ["query"],
    },
  },
  {
    name: "teams_my_mentions",
    description: "Recent Teams messages that @mention me.",
    inputSchema: {
      type: "object",
      properties: {
        hours: { type: "number", description: "Look back this far. Default 24, max 168" },
        top: { type: "number", description: "Default 25, max 100" },
        raw,
      },
    },
  },
  {
    name: "teams_search_users",
    description: "Find people in the organization by the start of their name or email.",
    inputSchema: {
      type: "object",
      properties: { query: { type: "string" }, top: { type: "number", description: "Default 10, max 50" } },
      required: ["query"],
    },
  },
  {
    name: "teams_get_user",
    description: "Profile of a person by email, ID or exact full name. Omit user for my own.",
    inputSchema: { type: "object", properties: { user: { type: "string" } } },
  },
  {
    name: "teams_download_images",
    description: "View images pasted into a Teams message, shown there as [image ID]. Pass savePath to write them to disk.",
    inputSchema: {
      type: "object",
      properties: {
        ...target,
        parentId,
        messageId: { type: "string" },
        contentId: { type: "string", description: "One image. Default all" },
        savePath: { type: "string", description: "File path. Several images get -1, -2 added" },
      },
    },
  },
];

const WRITE_TOOLS: Tool[] = [
  {
    name: "teams_send_message",
    description: "Send a Teams message to a person (to), or a chat or channel (link or IDs). A link to a post, or parentId, replies in that thread. The result says who got it.",
    inputSchema: {
      type: "object",
      properties: {
        to,
        ...target,
        parentId,
        message: { type: "string" },
        ...outgoing,
        images: { type: "array", items: { type: "string" }, description: "Local paths or URLs shown inline" },
      },
      required: ["message"],
    },
  },
  {
    name: "teams_send_file",
    description: "Upload a local file and post it to a person, chat, channel or thread, with an optional message.",
    inputSchema: {
      type: "object",
      properties: {
        to,
        ...target,
        parentId,
        filePath: { type: "string" },
        fileName: { type: "string", description: "Name to show. Default the file's own" },
        message: { type: "string" },
        ...outgoing,
      },
      required: ["filePath"],
    },
  },
  {
    name: "teams_update_message",
    description: "Edit a Teams message I sent. Replaces the whole text.",
    inputSchema: {
      type: "object",
      properties: { ...target, parentId, messageId: { type: "string" }, message: { type: "string" }, ...outgoing },
      required: ["message"],
    },
  },
  {
    name: "teams_delete_message",
    description: "Delete a Teams message I sent.",
    inputSchema: {
      type: "object",
      properties: { ...target, parentId, messageId: { type: "string" } },
    },
  },
  {
    name: "teams_react",
    description: "Add or remove my reaction on a Teams message.",
    inputSchema: {
      type: "object",
      properties: {
        ...target,
        parentId,
        messageId: { type: "string" },
        reaction: { type: "string", description: "Emoji such as 👍, or like, heart, laugh, surprised, sad, angry" },
        remove: { type: "boolean" },
      },
      required: ["reaction"],
    },
  },
  {
    name: "teams_create_chat",
    description: "Open a Teams chat. One person returns the existing 1:1 chat if there is one, several start a group.",
    inputSchema: {
      type: "object",
      properties: {
        users: { type: "array", items: { type: "string" }, description: "Emails, user IDs, or exact full names, without me" },
        topic: { type: "string", description: "Group chats only" },
      },
      required: ["users"],
    },
  },
  {
    name: "teams_add_chat_members",
    description: "Add people to a Teams group chat.",
    inputSchema: {
      type: "object",
      properties: { chatId: { type: "string" }, users: { type: "array", items: { type: "string" } } },
      required: ["chatId", "users"],
    },
  },
];

export const ALL_TEAMS_TOOLS = [...READ_TOOLS, ...WRITE_TOOLS];
const WRITE_NAMES = new Set(WRITE_TOOLS.map((t) => t.name));

/** Nothing without a Teams sign-in, so PAT users don't carry tools that can't work. */
export function teamsTools(session: AuthSession): Tool[] {
  if (!session.teamsEnabled) return [];
  return session.readOnly ? READ_TOOLS : [...READ_TOOLS, ...WRITE_TOOLS];
}

/** Teams section for auth_status. */
export async function teamsStatus(graph: GraphClient): Promise<string> {
  const { session } = graph;
  if (!session.teamsEnabled) {
    return "Teams: off. Call sign_in to turn it on. A PAT can't reach Teams.";
  }
  try {
    const me = await graph.getMe();
    const missing = missingTeamsScopes(session.teamsScopes, session.readOnly);
    return [
      `Teams: connected as ${me.displayName ?? me.userPrincipalName ?? me.id}${session.readOnly ? " (read-only)" : ""}`,
      missing.length ? `  Not granted: ${missing.join(", ")}` : "",
    ].filter(Boolean).join("\n");
  } catch (e) {
    return `Teams: FAILED. ${e instanceof Error ? e.message : e}`;
  }
}

// ═════════════════════════════════════════════════════════════════════════════
// Handler
// ═════════════════════════════════════════════════════════════════════════════

export async function handleTeamsTool(graph: GraphClient, name: string, args: Args): Promise<CallToolResult> {
  try {
    if (!graph.session.teamsEnabled) return { ...ok(await teamsStatus(graph)), isError: true };
    if (graph.session.readOnly && WRITE_NAMES.has(name)) {
      throw new Error(`${name} is off: signed in with --read-only`);
    }

    args = expandLink(args);
    switch (name) {
      // ── Discovery ──────────────────────────────────────────────────────────
      case "teams_list_chats": {
        const q = opt<string>(args, "query")?.toLowerCase();
        const { items, more } = await graph.listChats(clamp(opt(args, "top"), 15, 50), (c) =>
          !q || [c.topic, ...(c.members ?? []).flatMap((m) => [m.displayName, m.email])]
            .some((s) => s?.toLowerCase().includes(q)));
        if (!items.length) return ok(q ? `No chats match "${q}".` : "No chats.");
        return ok(items.map(fmtChat).join("\n\n") + (more ? "\n\nMore chats exist. Narrow with query or raise top." : ""));
      }

      case "teams_list_teams": {
        const teams = await graph.listTeams();
        return ok(teams.map((t) =>
          `${t.displayName}${t.isArchived ? " (archived)" : ""}${t.description ? ` · ${t.description}` : ""}\n  teamId: ${t.id}`,
        ).join("\n") || "No teams.");
      }

      case "teams_list_channels": {
        const channels = await graph.listChannels(need(args, "teamId"));
        return ok(channels.map((c) =>
          `${c.displayName}${c.membershipType && c.membershipType !== "standard" ? ` (${c.membershipType})` : ""}${c.description ? ` · ${c.description}` : ""}\n  channelId: ${c.id}`,
        ).join("\n") || "No channels.");
      }

      case "teams_list_members": {
        const chatId = opt<string>(args, "chatId");
        const members = await graph.listMembers(chatId ? { chatId } : { teamId: need(args, "teamId") });
        return ok(members.map(member).join("\n") || "No members.");
      }

      case "teams_search_users": {
        const query = need(args, "query");
        const users = await graph.searchUsers(query, clamp(opt(args, "top"), 10, 50));
        return ok(users.map(person).join("\n") || `No one's name or email starts with "${query}".`);
      }

      case "teams_get_user": {
        const user = opt<string>(args, "user");
        return ok(person(user ? await graph.findPerson(user) : await graph.getMe()));
      }

      // ── Reading ────────────────────────────────────────────────────────────
      case "teams_get_messages": {
        if (opt(args, "to")) throw new Error("This link names a person, not a chat. Find the chat with teams_list_chats");
        const where = conversation(args);
        const isChat = "chatId" in where;
        const sender = opt<string>(args, "fromUser");
        const linked = opt<string>(args, "messageId");
        const thread = isChat ? parent(args, where) : opt<string>(args, "parentId") ?? linked;
        // Chat message IDs are their time in ms, so this puts the linked message first
        const until = date(args, "until") ?? (isChat && linked ? new Date(Number(linked) + 1) : undefined);
        const [{ items, more }, post] = await Promise.all([
          graph.listMessages(where, {
            limit: clamp(opt(args, "top"), 20, 200),
            since: date(args, "since"),
            until,
            fromUserId: sender ? (await graph.findPerson(sender)).id : undefined,
            parentId: thread,
          }),
          // Replies make little sense without the post they answer
          thread && !opt(args, "until") ? graph.getMessage(where, thread).catch(() => undefined) : undefined,
        ]);
        const oldest = items.at(-1)?.createdDateTime;
        const hint = !more ? "" : oldest
          ? `\n\nOlder messages exist. Call again with until: ${oldest}`
          : "\n\nStopped before reaching the end. Narrow with until.";
        const body = items.map((m) => fmtMessage(m, args["raw"] === true)).join("\n\n") || (thread ? "No replies." : "No messages match.");
        return ok(`${post ? `Post:\n${fmtMessage(post, args["raw"] === true)}\n\nReplies, newest first:\n` : ""}${body}${hint}`);
      }

      case "teams_search_messages":
      case "teams_my_mentions": {
        const mentions = name === "teams_my_mentions";
        const size = clamp(opt(args, "top"), mentions ? 25 : 15, 100);
        const skip = Math.max(0, opt<number>(args, "skip") ?? 0);
        const cutoff = Date.now() - clamp(opt(args, "hours"), 24, 168) * 3_600_000;
        const query = mentions
          ? `IsMentioned:true sent>=${new Date(cutoff).toISOString().slice(0, 10)}`
          : need(args, "query");
        const res = await graph.search(query, skip, size, !mentions && args["ranked"] !== false);
        // KQL only takes whole days, so trim mentions to the hours asked for
        const hits = mentions
          ? res.hits.filter((h) => !h.resource.createdDateTime || Date.parse(h.resource.createdDateTime) >= cutoff)
          : res.hits;
        if (!hits.length) return ok(mentions ? "No recent mentions." : "No messages match.");
        const lines = hits.map(({ summary, resource: r }) => {
          const ch = r.channelIdentity;
          const place = ch?.channelId ? `teamId: ${ch.teamId} · channelId: ${ch.channelId}` : `chatId: ${r.chatId ?? "?"}`;
          const m = r.body?.content ? r : { ...r, body: { content: summary ?? "" } };
          return `${fmtMessage(m, args["raw"] === true)}\n  ${place}${r.webLink ? `\n  ${r.webLink}` : ""}`;
        });
        const more = !res.more ? "" : mentions
          ? "\n\nMore mentions exist. Raise top."
          : `\n\nMore results. Call again with skip: ${skip + res.hits.length}`;
        return ok(lines.join("\n\n") + more);
      }

      case "teams_download_images": {
        const where = conversation(args);
        const id = need(args, "messageId");
        const under = parent(args, where);
        const one = opt<string>(args, "contentId");
        const ids = one ? [one] : hostedContentIds((await graph.getMessage(where, id, under)).body?.content ?? "");
        if (!ids.length) return ok("No pasted images in this message. Shared files are listed as attachments with a link.");

        const savePath = opt<string>(args, "savePath");
        const content: CallToolResult["content"] = [];
        const images = await Promise.all(ids.map((contentId) => graph.downloadHosted(where, id, contentId, under)));
        for (const [i, contentId] of ids.entries()) {
          const bytes = images[i]!;
          const { type, ext } = sniff(bytes);
          if (savePath) {
            const given = extname(savePath);
            const stem = given ? savePath.slice(0, -given.length) : savePath;
            const path = resolve(`${stem}${ids.length > 1 ? `-${i + 1}` : ""}${given || ext}`);
            await writeFile(path, bytes, { flag: "wx" }); // never overwrite
            content.push({ type: "text", text: `Saved ${path} (${type}, ${bytes.length} bytes)` });
          } else if (type.startsWith("image/")) {
            content.push({ type: "image", data: bytes.toString("base64"), mimeType: type });
          } else {
            content.push({ type: "text", text: `${contentId} is ${type}, not an image. Pass savePath to keep it.` });
          }
        }
        return { content };
      }

      // ── Writing ────────────────────────────────────────────────────────────
      case "teams_send_message": {
        const [dest, message, images] = await Promise.all([
          destination(graph, args),
          compose(graph, args, need(args, "message")),
          Promise.all((opt<string[]>(args, "images") ?? []).map(loadImage)),
        ]);
        if (images.length) {
          message.body!.content += images.map((_, i) => `<p><img src="../hostedContents/${i + 1}/$value"></p>`).join("");
          message.hostedContents = images.map((img, i) => ({
            "@microsoft.graph.temporaryId": String(i + 1),
            contentBytes: Buffer.from(img.bytes).toString("base64"),
            contentType: img.type,
          }));
        }
        return sentTo(dest.under ? "Reply" : "Message", dest, await graph.sendMessage(dest.where, message, dest.under));
      }

      case "teams_send_file": {
        const filePath = need(args, "filePath");
        // Settle these first, so a wrong name fails before anything is uploaded
        const [dest, message] = await Promise.all([
          destination(graph, args), compose(graph, args, opt<string>(args, "message") ?? ""),
        ]);
        const { attachment, size } = await graph.uploadFile(dest.where, filePath, opt(args, "fileName"));
        message.body!.content += `<attachment id="${attachment.id}"></attachment>`;
        message.attachments = [attachment];
        return sentTo(`${attachment.name || basename(filePath)} (${Math.ceil(size / 1024)} KB)`, dest, await graph.sendMessage(dest.where, message, dest.under));
      }

      case "teams_update_message": {
        const where = conversation(args);
        const id = need(args, "messageId");
        const under = parent(args, where);
        await graph.updateMessage(where, id, await compose(graph, args, need(args, "message")), under);
        return ok(`Message ${id} updated.`);
      }

      case "teams_delete_message": {
        const where = conversation(args);
        const id = need(args, "messageId");
        await graph.deleteMessage(where, id, parent(args, where));
        return ok(`Message ${id} deleted.`);
      }

      case "teams_react": {
        const where = conversation(args);
        const reaction = need(args, "reaction");
        const remove = args["remove"] === true;
        await graph.react(where, need(args, "messageId"), reaction, remove, parent(args, where));
        return ok(`Reaction ${reaction} ${remove ? "removed" : "added"}.`);
      }

      case "teams_create_chat": {
        const users = opt<string[]>(args, "users") ?? [];
        if (!users.length) throw new Error("users is required");
        const found = await Promise.all(users.map((u) => graph.findPerson(u)));
        const chat = await graph.createChat(found.map((u) => u.id), opt(args, "topic"));
        return ok(`${chat.chatType} chat with ${found.map((u) => u.displayName ?? u.id).join(", ")}\n  chatId: ${chat.id}`);
      }

      case "teams_add_chat_members": {
        const chatId = need(args, "chatId");
        const users = opt<string[]>(args, "users") ?? [];
        if (!users.length) throw new Error("users is required");
        let failed = 0;
        const lines: string[] = [];
        for (const u of users) {
          try {
            const found = await graph.findPerson(u);
            await graph.addChatMember(chatId, found.id);
            lines.push(`Added ${found.displayName ?? u}`);
          } catch (e) {
            failed++;
            lines.push(`Failed ${u}: ${e instanceof Error ? e.message : e}`);
          }
        }
        return { ...ok(lines.join("\n")), ...(failed === users.length ? { isError: true } : {}) };
      }

      default:
        return { content: [{ type: "text", text: `Unknown tool: ${name}` }], isError: true };
    }
  } catch (e) {
    return fail(e, graph.session);
  }
}
