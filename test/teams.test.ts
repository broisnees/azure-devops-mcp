import { afterEach, beforeEach, expect, test } from "bun:test";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { AuthSession, missingTeamsScopes } from "../src/auth.ts";
import { AzureDevOpsClient } from "../src/client.ts";
import { GraphClient } from "../src/graph.ts";
import { handleTeamsTool, teamsTools } from "../src/teams.ts";
import { parseTeamsLink } from "../src/teams-link.ts";
import { hostedContentIds, toMarkdown, toTeamsHtml } from "../src/teams-format.ts";

// Everything runs against a temp HOME and a fake fetch: no real credentials, no network.

const ENV = ["HOME", "AZURE_PAT", "AZURE_ORG", "AZURE_PROJECT", "AUTH_TOKEN"] as const;
const savedEnv = Object.fromEntries(ENV.map((k) => [k, process.env[k]]));
const realFetch = globalThis.fetch;

interface Call { method: string; url: string; auth: string | null; body: any }
let calls: Call[] = [];
let home = "";

type Reply = { status?: number; json?: unknown; bytes?: Uint8Array };
function mock(handler: (c: Call) => Reply | undefined) {
  let n = 0;
  globalThis.fetch = (async (input: any, init: any = {}) => {
    const headers = new Headers(init.headers);
    const url = String(input);
    const form = headers.get("content-type")?.includes("urlencoded");
    const body = typeof init.body !== "string" ? init.body : form ? Object.fromEntries(new URLSearchParams(init.body)) : JSON.parse(init.body);
    const call = { method: init.method ?? "GET", url, auth: headers.get("authorization"), body };
    calls.push(call);
    const custom = handler(call);
    if (custom) {
      return new Response((custom.bytes as any) ?? (custom.json === undefined ? null : JSON.stringify(custom.json)), { status: custom.status ?? 200 });
    }
    if (url.includes("/oauth2/v2.0/token")) {
      const kind = body.scope.includes("graph.microsoft.com") ? "graph" : "ado";
      n++;
      return Response.json({ access_token: `${kind}-${n}`, expires_in: 3600, refresh_token: `refresh-${n}` });
    }
    const path = url.replace("https://graph.microsoft.com/v1.0", "").split("?")[0]!;
    if (path === "/me") return Response.json({ id: "me", displayName: "Me" });
    if (/^\/chats\/[^/]+$/.test(path)) return Response.json({ id: "x", chatType: "oneOnOne", members: [{ userId: "me", displayName: "Me" }, { userId: "s", displayName: "Sita Rai", email: "sita@contoso.com" }] });
    if (/^\/teams\/[^/]+$/.test(path)) return Response.json({ displayName: "Mercury" });
    if (/^\/teams\/[^/]+\/channels\/[^/]+$/.test(path)) return Response.json({ displayName: "Updates" });
    throw new Error(`Unexpected ${call.method} ${url}`);
  }) as typeof fetch;
}

const SCOPES = ["User.Read", "Chat.ReadWrite", "ChannelMessage.Read.All"];
const signIn = (extra: object = {}) => ({
  type: "oauth", org: "contoso", project: "Web", token: "ado-0", expiresAt: Date.now() + 3600_000,
  signInId: "one", refreshToken: "refresh-0", clientId: "app", tenantId: "organizations", teamsScopes: SCOPES, ...extra,
});
const file = () => join(home, ".azure-mcp-auth.json");
const store = (auth: object) => writeFile(file(), JSON.stringify(auth));
const stored = async () => JSON.parse(await readFile(file(), "utf8"));
const api = () => calls.filter((c) => !c.url.includes("/oauth2/"));
const posts = () => api().filter((c) => c.method === "POST");
const text = (r: any) => r.content.map((c: any) => c.text ?? `<${c.type}>`).join("\n");

async function teams(extra: object = {}) {
  await store(signIn(extra));
  return new GraphClient(await AuthSession.load());
}

beforeEach(async () => {
  home = await mkdtemp(join(tmpdir(), "azure-mcp-test-"));
  for (const k of ENV) delete process.env[k];
  process.env["HOME"] = home;
  calls = [];
});
afterEach(async () => {
  globalThis.fetch = realFetch;
  for (const k of ENV) savedEnv[k] === undefined ? delete process.env[k] : (process.env[k] = savedEnv[k]);
  await rm(home, { recursive: true, force: true });
});

// ── One sign-in ───────────────────────────────────────────────────────────────

test("one refresh token yields a DevOps token and a Graph token", async () => {
  mock((c) => c.url.includes("/projects") ? { json: { value: [] } } : /\/me(\?|$)/.test(c.url) ? { json: { id: "me" } } : undefined);
  await store(signIn({ expiresAt: Date.now() - 1 }));
  const session = await AuthSession.load();
  await new AzureDevOpsClient(session).listProjects();
  await new GraphClient(session).getMe();

  expect(calls.filter((c) => c.url.includes("/oauth2/")).map((c) => [c.body.client_id, c.body.refresh_token])).toEqual([
    ["app", "refresh-0"],
    ["app", "refresh-1"],
  ]);
  expect(api().map((c) => c.auth)).toEqual(["Bearer ado-1", "Bearer graph-2"]);
  expect(await stored()).toMatchObject({ token: "ado-1", refreshToken: "refresh-2", project: "Web" });
});

test("a DevOps 401 renews the token once and repeats the call", async () => {
  mock((c) => c.url.includes("/projects") ? (c.auth === "Bearer ado-0" ? { status: 401, json: {} } : { json: { value: [] } }) : undefined);
  await store(signIn());
  await new AzureDevOpsClient(await AuthSession.load()).listProjects();
  expect(api().map((c) => c.auth)).toEqual(["Bearer ado-0", "Bearer ado-1"]);
});

test("parallel calls share one refresh", async () => {
  mock((c) => c.url.includes("graph.microsoft.com/v1.0") ? { json: { value: [] } } : undefined);
  const g = await teams();
  await Promise.all([g.listTeams(), g.listTeams(), g.listTeams()]);
  expect(calls.filter((c) => c.url.includes("/oauth2/")).length).toBe(1);
});

test("env PAT drives DevOps while Teams keeps the stored sign-in, and switch_project leaves it alone", async () => {
  mock((c) => c.url.includes("/projects") ? { json: { value: [] } } : /\/me(\?|$)/.test(c.url) ? { json: { id: "me" } } : undefined);
  await store(signIn());
  Object.assign(process.env, { AZURE_PAT: "pat", AZURE_ORG: "contoso", AZURE_PROJECT: "Web" });
  const session = await AuthSession.load();
  await new AzureDevOpsClient(session).listProjects();
  await new GraphClient(session).getMe();
  expect(api().map((c) => c.auth)).toEqual([`Basic ${btoa(":pat")}`, "Bearer graph-1"]);

  await new AzureDevOpsClient(session).setProject("Other");
  expect(await stored()).toMatchObject({ type: "oauth", project: "Web", refreshToken: "refresh-1" });
});

test("an old process does not write its tokens over a newer sign-in", async () => {
  mock(() => undefined);
  const g = await teams();
  await store(signIn({ signInId: "two", refreshToken: "newer" }));
  await g.session.graphToken();
  // It moves to the newer sign-in instead of overwriting it or failing
  expect(calls[0]!.body.refresh_token).toBe("newer");
  expect(await stored()).toMatchObject({ signInId: "two", refreshToken: "refresh-1" });
});

test("PAT and DevOps-only sign-ins get no Teams tools, read-only gets no write tools", async () => {
  mock(() => undefined);
  await store({ type: "pat", org: "contoso", token: "pat" });
  const pat = await AuthSession.load();
  expect(teamsTools(pat)).toEqual([]);
  const refused = await handleTeamsTool(new GraphClient(pat), "teams_list_teams", {});
  expect(refused.isError).toBe(true);
  expect(text(refused)).toContain("sign_in");

  expect(teamsTools((await teams({ teamsScopes: undefined })).session)).toEqual([]);
  expect(teamsTools((await teams()).session).length).toBe(17);
  const ro = await teams({ readOnly: true });
  expect(teamsTools(ro.session).length).toBe(10);
  expect((await handleTeamsTool(ro, "teams_send_message", { chatId: "c", message: "x" })).isError).toBe(true);
  expect(calls).toEqual([]);
});

test("DevOps credentials are not sent to other hosts", async () => {
  mock(() => ({ bytes: new Uint8Array([1]) }));
  await store(signIn());
  const client = new AzureDevOpsClient(await AuthSession.load());
  await client.downloadAttachment("https://dev.azure.com/contoso/a.png");
  await client.downloadAttachment("https://evil.example/a.png");
  await client.downloadAttachment("https://dev.azure.com.evil.example/a.png");
  expect(calls.map((c) => c.auth)).toEqual(["Bearer ado-0", null, null]);
});

test("missing scopes accept broader grants", () => {
  expect(missingTeamsScopes(["User.Read.All", "Team.ReadBasic.All", "Channel.ReadBasic.All", "TeamMember.Read.All", "chat.readwrite"], true))
    .toEqual(["ChannelMessage.Read.All"]);
});

// ── Tools ─────────────────────────────────────────────────────────────────────

test("send to chat: markdown, escaped HTML, mentions", async () => {
  mock((c) => c.url.includes("/users/") ? { json: { id: "u1", displayName: "John Doe" } } : c.method === "POST" && c.url.includes("/chats/") ? { status: 201, json: { id: "m1" } } : undefined);
  const r = await handleTeamsTool(await teams(), "teams_send_message", {
    chatId: "19:a@thread.v2", message: "**hi** @john_doe <script>x</script> and @john_doe",
    mentions: [{ mention: "john_doe", userId: "john@contoso.com" }],
  });
  expect(text(r)).toBe("Message sent to Sita Rai <sita@contoso.com>. id: m1");
  const post = posts().at(-1)!;
  expect(post.url).toBe("https://graph.microsoft.com/v1.0/chats/19%3Aa%40thread.v2/messages");
  expect(post.body.body.content).toBe('<p><strong>hi</strong> <at id="0">John Doe</at> &lt;script&gt;x&lt;/script&gt; and <at id="1">John Doe</at></p>');
  expect(post.body.mentions.map((m: any) => [m.id, m.mentioned.user.id])).toEqual([[0, "u1"], [1, "u1"]]);
});

test("reply in a channel thread with an inline image", async () => {
  mock((c) => c.method === "POST" && c.url.includes("/teams/") ? { json: { id: "r1" } } : undefined);
  const png = join(home, "a.png");
  await writeFile(png, Buffer.from([0x89, 0x50, 0x4e, 0x47, 1, 2]));
  await handleTeamsTool(await teams(), "teams_send_message", { teamId: "t", channelId: "c", parentId: "p", message: "see", images: [png] });
  const post = posts().at(-1)!;
  expect(post.url).toEndWith("/teams/t/channels/c/messages/p/replies");
  expect(post.body.body.content).toContain('src="../hostedContents/1/$value"');
  expect(post.body.hostedContents[0]).toMatchObject({ "@microsoft.graph.temporaryId": "1", contentType: "image/png" });
});

test("a dropped connection never sends a message twice", async () => {
  mock((c) => { if (c.method === "POST" && c.url.includes("/chats/")) throw new Error("socket closed"); return undefined; });
  const r = await handleTeamsTool(await teams(), "teams_send_message", { chatId: "c", message: "x" });
  expect(r.isError).toBe(true);
  expect(text(r)).toContain("may have gone through");
  expect(posts().length).toBe(1);
});

test("chat messages: page until since, filter by date, newest first", async () => {
  const msg = (id: string, day: string) => ({ id, createdDateTime: `2026-12-${day}T10:00:00Z`, from: { user: { displayName: "Sita" } }, body: { content: `<p>${id}</p>` } });
  mock((c) => c.url.includes("skiptoken") ? { json: { value: [msg("c", "20"), msg("d", "10")], "@odata.nextLink": "https://graph.microsoft.com/v1.0/never" } }
    : c.url.includes("/messages?") ? { json: { value: [msg("a", "23"), msg("b", "22")], "@odata.nextLink": "https://graph.microsoft.com/v1.0/x?skiptoken=1" } } : undefined);
  const out = text(await handleTeamsTool(await teams(), "teams_get_messages", { chatId: "c", since: "2026-12-15", until: "2026-12-24" }));
  expect(out.match(/id: \w/g)).toEqual(["id: a", "id: b", "id: c"]);
  expect(out).not.toContain("Older messages exist");
  expect(decodeURIComponent(api()[0]!.url)).toContain("$filter=createdDateTime lt 2026-12-24T00:00:00.000Z");
});

test("a next link to another host gets no token", async () => {
  mock((c) => c.url.includes("joinedTeams") ? { json: { value: [], "@odata.nextLink": "https://evil.example/x" } } : undefined);
  expect((await handleTeamsTool(await teams(), "teams_list_teams", {})).isError).toBe(true);
  expect(api().length).toBe(1);
});

test("file to chat uploads, shares, then posts", async () => {
  mock((c) => c.url.endsWith("/me/drive") ? { json: { id: "d" } }
    : c.method === "PUT" ? { json: { id: "i", name: "note 1.txt", webUrl: "https://sp/raw", eTag: '"{GUID-1},2"' } }
    : c.url.endsWith("/createLink") ? { json: { link: { webUrl: "https://sp/link" } } }
    : c.url.endsWith("/messages") ? { json: { id: "m" } } : undefined);
  const f = join(home, "note.txt");
  await writeFile(f, "hello");
  const r = await handleTeamsTool(await teams(), "teams_send_file", { chatId: "c", filePath: f });
  expect(text(r)).toContain("note 1.txt (1 KB) sent to Sita Rai");
  expect(posts().at(-1)!.body).toMatchObject({
    body: { content: '<attachment id="GUID-1"></attachment>' },
    attachments: [{ id: "GUID-1", contentType: "reference", contentUrl: "https://sp/link" }],
  });
});

test("large files go up in chunks without a Graph token", async () => {
  mock((c) => c.url.endsWith("/filesFolder") ? { json: { id: "f", parentReference: { driveId: "d" } } }
    : c.url.endsWith("/createUploadSession") ? { json: { uploadUrl: "https://upload.example/s" } }
    : c.url.startsWith("https://upload") ? { status: 200, json: { id: "i", webUrl: "u", eTag: '"{G},1"' } }
    : c.url.endsWith("/messages") ? { json: { id: "m" } } : undefined);
  const f = join(home, "big.bin");
  await writeFile(f, new Uint8Array(5 * 1024 * 1024));
  expect((await handleTeamsTool(await teams(), "teams_send_file", { teamId: "t", channelId: "c", filePath: f })).isError).toBeUndefined();
  const chunks = calls.filter((c) => c.url.startsWith("https://upload"));
  expect(chunks.map((c) => [c.body.length, c.auth])).toEqual([[3276800, null], [1966080, null]]);
});

test("images download inline, and saving never overwrites", async () => {
  const png = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0, 0]);
  mock((c) => c.url.endsWith("/$value") ? { bytes: png } : c.url.includes("/messages/m") ? { json: { id: "m", body: { content: '<img src="https://graph.microsoft.com/v1.0/chats/c/messages/m/hostedContents/aWQ=/$value">' } } } : undefined);
  const g = await teams();
  expect((await handleTeamsTool(g, "teams_download_images", { chatId: "c", messageId: "m" })).content[0]).toMatchObject({ type: "image", mimeType: "image/png" });
  const savePath = join(home, "shot");
  expect(text(await handleTeamsTool(g, "teams_download_images", { chatId: "c", messageId: "m", savePath }))).toContain("shot.png");
  expect((await handleTeamsTool(g, "teams_download_images", { chatId: "c", messageId: "m", savePath })).isError).toBe(true);
});

test("delete, react and create chat hit the right endpoints", async () => {
  mock((c) => /\/me(\?|$)/.test(c.url) ? { json: { id: "me" } } : c.url.includes("/users/b") ? { json: { id: "b", displayName: "B" } }
    : c.url.endsWith("/chats") ? { json: { id: "new", chatType: "oneOnOne" } } : c.method === "POST" && c.url.includes("graph") && !c.url.includes("oauth2") ? { status: 204 } : undefined);
  const g = await teams();
  await handleTeamsTool(g, "teams_delete_message", { chatId: "c", messageId: "m" });
  await handleTeamsTool(g, "teams_react", { teamId: "t", channelId: "c", parentId: "p", messageId: "r", reaction: "👍", remove: true });
  const made = await handleTeamsTool(g, "teams_create_chat", { users: ["b@contoso.com"] });
  expect(text(made)).toContain("chatId: new");
  expect(posts().map((c) => c.url.replace("https://graph.microsoft.com/v1.0", ""))).toEqual([
    "/users/me/chats/c/messages/m/softDelete",
    "/teams/t/channels/c/messages/p/replies/r/unsetReaction",
    "/chats",
  ]);
  expect(posts()[2]!.body.members.length).toBe(2);
});

test("bad targets fail before any request, 403 names the missing permission", async () => {
  mock((c) => c.url.includes("joinedTeams") ? { status: 403, json: { error: { code: "Forbidden", message: "no" } } } : undefined);
  const g = await teams();
  for (const a of [{}, { chatId: "c", teamId: "t" }, { teamId: "t" }, { chatId: "c", parentId: "p" }]) {
    expect((await handleTeamsTool(g, "teams_get_messages", a)).isError).toBe(true);
  }
  expect(calls).toEqual([]);
  expect(text(await handleTeamsTool(g, "teams_list_teams", {}))).toContain("Team.ReadBasic.All");
});

// ── Who and where ─────────────────────────────────────────────────────────────

const CHANNEL = "https://teams.cloud.microsoft/l/channel/19%3Aabc%40thread.tacv2/Updates?groupId=team-1&tenantId=t";
const at = (rest: string) => `https://teams.microsoft.com/l/${rest}`;

test("Teams links give the exact channel, post, reply or chat", () => {
  const ch = { teamId: "team-1", channelId: "19:abc@thread.tacv2" };
  expect(parseTeamsLink(CHANNEL)).toEqual(ch);
  const post = at("message/19:abc@thread.tacv2/111?tenantId=t&groupId=team-1&parentMessageId=111&teamName=M&channelName=U");
  expect(parseTeamsLink(post)).toEqual({ ...ch, messageId: "111" });
  expect(parseTeamsLink(post.replace("/111?", "/222?"))).toEqual({ ...ch, messageId: "222", parentId: "111" });
  expect(parseTeamsLink(at("message/19:x@thread.v2/333?context=%7B%22contextType%22%3A%22chat%22%7D"))).toEqual({ chatId: "19:x@thread.v2", messageId: "333" });
  expect(parseTeamsLink(at("chat/19%3Ax%40unq.gbl.spaces/conversations"))).toEqual({ chatId: "19:x@unq.gbl.spaces" });
  expect(parseTeamsLink(at("chat/0/0?users=a@b.c"))).toEqual({ users: ["a@b.c"] });
  expect(parseTeamsLink(at("team/19%3Az/conversations?groupId=team-1"))).toEqual({ teamId: "team-1" });
  for (const bad of ["https://evil.example/l/channel/a/b?groupId=c", "https://teams.microsoft.com.evil.example/l/chat/19:x/0", at("channel/19%3Aabc/Updates"), at("meetup-join/x")]) {
    expect(() => parseTeamsLink(bad)).toThrow();
  }
});

test("a channel link posts, a post or reply link answers in that thread", async () => {
  mock((c) => c.method === "POST" && c.url.includes("/teams/") ? { json: { id: "m", webUrl: "https://teams/m" } } : undefined);
  const g = await teams();
  const send = async (link: object) => text(await handleTeamsTool(g, "teams_send_message", { message: "hi", ...link }));
  expect(await send({ link: CHANNEL })).toBe("Message sent to Updates in Mercury. id: m\nhttps://teams/m");
  const post = at("message/19:abc@thread.tacv2/111?groupId=team-1&parentMessageId=111");
  expect(await send({ link: post })).toContain("Reply sent in the thread to Updates in Mercury");
  await send({ channelId: post.replace("/111?", "/222?") }); // pasted into the wrong field
  const base = "/teams/team-1/channels/19%3Aabc%40thread.tacv2/messages";
  expect(posts().map((c) => c.url.split("v1.0")[1])).toEqual([base, `${base}/111/replies`, `${base}/111/replies`]);
});

test("reading a thread link shows the post and its replies", async () => {
  const msg = (id: string) => ({ id, createdDateTime: "2026-12-20T10:00:00Z", from: { user: { displayName: "Sita" } }, body: { content: `text-${id}` } });
  mock((c) => c.url.includes("/111/replies") ? { json: { value: [msg("222")] } } : c.url.endsWith("/messages/111") ? { json: msg("111") } : undefined);
  const out = text(await handleTeamsTool(await teams(), "teams_get_messages", { link: at("message/19:abc@thread.tacv2/222?groupId=team-1&parentMessageId=111") }));
  expect(out).toMatch(/^Post:[^]*text-111[^]*Replies, newest first:[^]*text-222/);
});

test("a message goes to the one person meant, or to nobody", async () => {
  const people = [
    { id: "s1", displayName: "Sita Rai", mail: "sita@contoso.com" },
    { id: "s2", displayName: "Sita Raimajhi", mail: "raimajhi@contoso.com" },
    { id: "h1", displayName: "Hari Lal", mail: "hari1@contoso.com" }, { id: "h2", displayName: "Hari Lal", mail: "hari2@contoso.com" },
  ];
  mock((c) => {
    const url = decodeURIComponent(c.url);
    const name = url.match(/startswith\(displayName,'([^']+)'/)?.[1];
    if (name) return { json: { value: people.filter((p) => p.displayName.toLowerCase().startsWith(name.toLowerCase())) } };
    if (c.method === "POST" && url.endsWith("/chats")) return { json: { id: `chat-${c.body.members[1]["user@odata.bind"].match(/'(.+)'/)[1]}` } };
    if (c.method === "POST" && url.includes("/chats/")) return { json: { id: "m" } };
    return undefined;
  });
  const g = await teams();
  const send = (to: string, more = {}) => handleTeamsTool(g, "teams_send_message", { to, message: "hi", ...more });

  expect(text(await send("sita rai"))).toBe("Message sent to Sita Rai <sita@contoso.com>. id: m");
  expect(posts().map((c) => c.url.split("v1.0")[1])).toEqual(["/chats", "/chats/chat-s1/messages"]);
  calls = [];
  for (const [who, says] of [["Sita", "raimajhi@contoso.com"], ["Hari Lal", "2 people are called"], ["Nobody", "No one's name"]] as const) {
    const r = await send(who);
    expect(r.isError).toBe(true);
    expect(text(r)).toContain(says);
  }
  expect((await send("sita rai", { chatId: "c" })).isError).toBe(true);
  expect(posts()).toEqual([]);
});

// ── Formatting ────────────────────────────────────────────────────────────────

test("incoming HTML becomes Markdown", () => {
  const ids = [{ id: 0, mentioned: { user: { id: "j" } } }, { id: 1, mentioned: { user: { id: "j" } } }, { id: 2, mentioned: { user: { id: "k" } } }];
  expect(toMarkdown('<p><at id="0">John</at>&nbsp;<at id="1">Doe</at><at id="2">Kim</at> <b>ok</b></p><attachment id="x"></attachment>', ids)).toBe("@John Doe @Kim **ok**");
  expect(toMarkdown("<table><thead><tr><th>A</th></tr></thead><tbody><tr><td>1</td></tr></tbody></table>")).toBe("| A |\n| --- |\n| 1 |");
  const img = '<img src="https://graph.microsoft.com/v1.0/x/hostedContents/abc=/$value" itemid="z">';
  expect(toMarkdown(img)).toBe("[image abc=]");
  expect(hostedContentIds(img + img)).toEqual(["abc="]);
  expect(toMarkdown("<systemEventMessage/>")).toBe("");
});

test("outgoing text drops unsafe links and handles overlapping mentions", () => {
  expect(toTeamsHtml("[x](javascript:alert) [y](https://a.b)", "markdown").content).toBe('<p>x <a href="https://a.b">y</a></p>');
  const people = [{ mention: "jo", userId: "1", displayName: "Jo" }, { mention: "jo.lee@c.com", userId: "2", displayName: "Jo Lee" }];
  const r = toTeamsHtml("@jo.lee@c.com & @jo\nbye", "text", people);
  expect(r.content).toBe('<at id="0">Jo Lee</at> &amp; <at id="1">Jo</at><br>bye');
  expect(() => toTeamsHtml("hello", "text", people)).toThrow("not in the message text");
});
