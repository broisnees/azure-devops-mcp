import { afterEach, beforeEach, expect, test } from "bun:test";
import { mkdir, mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { AuthSession, openBrowser, signIn } from "../src/auth.ts";
import { Cache } from "../src/cache.ts";
import { AzureDevOpsClient } from "../src/client.ts";
import { SignInFlow } from "../src/sign-in.ts";
import { toMarkdown } from "../src/teams-format.ts";
import { checkArgs, pick } from "../src/tool.ts";
import { RENAMED, TOOLS, handleTool } from "../src/tools.ts";

// Temp HOME, fake fetch, fake browser: no real credentials, no network, nothing opens.

const ENV = ["HOME", "PATH", "AZURE_PAT", "AZURE_ORG", "AZURE_PROJECT", "AUTH_TOKEN", "AZURE_CLIENT_ID", "AZURE_TENANT_ID"] as const;
const savedEnv = Object.fromEntries(ENV.map((k) => [k, process.env[k]]));
const realFetch = globalThis.fetch;
const ROOT = join(import.meta.dir, "..");
let home = "";
let calls: Array<{ method: string; url: string; body: any }> = [];

function mock(handler: (method: string, url: string, body: any) => unknown) {
  globalThis.fetch = (async (input: any, init: any = {}) => {
    const body = typeof init.body === "string" && /^[[{]/.test(init.body) ? JSON.parse(init.body) : init.body;
    const call = { method: init.method ?? "GET", url: decodeURIComponent(String(input)), body };
    calls.push(call);
    const r = handler(call.method, call.url, body);
    if (r === undefined) throw new Error(`Unexpected ${call.method} ${call.url}`);
    return r instanceof Response ? r : Response.json(r);
  }) as typeof fetch;
}

const tool = (name: string) => TOOLS.find((t) => t.name === name)!;
const text = (r: any) => r.content.map((c: any) => c.text).join("\n");

async function client() {
  Object.assign(process.env, { AZURE_PAT: "pat", AZURE_ORG: "contoso", AZURE_PROJECT: "Web" });
  return new AzureDevOpsClient(await AuthSession.load());
}

beforeEach(async () => {
  home = await mkdtemp(join(tmpdir(), "azure-mcp-test-"));
  for (const k of ENV) if (k !== "PATH") delete process.env[k];
  process.env["HOME"] = home;
  calls = [];
});
afterEach(async () => {
  globalThis.fetch = realFetch;
  for (const k of ENV) savedEnv[k] === undefined ? delete process.env[k] : (process.env[k] = savedEnv[k]);
  await rm(home, { recursive: true, force: true });
});

// ── Arguments ─────────────────────────────────────────────────────────────────

test("arguments: harmless slips are fixed, the rest are errors", () => {
  expect(checkArgs(tool("get_work_item"), { workItemId: "#42" })).toEqual({ id: 42 });
  expect(checkArgs(tool("list_work_items"), { mine: "true", limit: 5, assignee: "me" })).toEqual({ mine: true, top: 5, assignedTo: "me" });
  expect(() => checkArgs(tool("get_work_item"), {})).toThrow("get_work_item needs: id");
  expect(() => checkArgs(tool("get_work_item"), { id: 1, colour: "red" })).toThrow('no parameter "colour"');
  expect(() => checkArgs(tool("get_work_item"), { id: "abc" })).toThrow("must be a number");
});

test("names match exactly, then by a unique part, and never by a guess", () => {
  const items = ["api", "chatbot-api", "chatbot-frontend"];
  const find = (n: string) => pick("repo", items, (i) => i, n);
  expect(find("API")).toBe("api");
  expect(find("front")).toBe("chatbot-frontend");
  expect(() => find("chatbot")).toThrow("chatbot-api, chatbot-frontend");
  expect(() => find("nope")).toThrow("Available: api");
});

test("every 1.x name still leads to a tool that takes its arguments", () => {
  const old: Record<string, object> = {
    list_child_work_items: { id: 1, recursive: true }, list_comments: { id: 1 }, get_work_item_history: { id: 1, top: 5 },
    update_comment: { id: 1, commentId: 2, text: "x" }, list_sprints: { team: "t" }, list_files: { repo: "r", path: "/" },
    list_pr_comments: { repo: "r", id: 1, includeResolved: false }, update_pr_thread: { repo: "r", id: 1, threadId: 2, status: "fixed" },
    manage_pr_reviewers: { repo: "r", id: 1, add: ["a@b.c"], remove: ["d@e.f"], required: true },
    get_build_logs: { buildId: 1, step: "x" }, get_build_timeline: { buildId: 1 },
    link_work_items: { sourceId: 1, targetId: 2, linkType: "System.LinkTypes.Related" },
  };
  expect(Object.keys(RENAMED).sort()).toEqual(Object.keys(old).sort());
  for (const [name, args] of Object.entries(old)) {
    const [to, mapped] = RENAMED[name]!(args as any);
    expect(() => checkArgs(tool(to), mapped)).not.toThrow();
  }
});

// ── Azure DevOps calls ────────────────────────────────────────────────────────

const item = (id: number, fields = {}) => ({ id, url: "", fields: { "System.Title": `T${id}`, "System.WorkItemType": "Task", "System.State": "New", "System.TeamProject": "Web", ...fields } });

test("list filters combine instead of dropping each other", async () => {
  mock((_m, url) => url.includes("/wiql") ? { workItems: [{ id: 1 }] } : url.includes("workitems") ? { value: [item(1)] } : url.includes("/states") ? { value: [{ name: "Active" }] } : url.includes("workitemtypes") ? { value: [{ name: "Task", states: [{ name: "Active" }] }] } : undefined);
  const c = await client();
  await handleTool(c, "list_work_items", { mine: true, keyword: "it's", type: "Task" });
  const wiql = calls.find((x) => x.url.includes("/wiql"))!.body.query;
  expect(wiql).toContain("[System.AssignedTo] = @me");
  expect(wiql).toContain("it''s");
  expect(wiql).toContain("[System.WorkItemType] = 'Task'");
});

test("a dropped connection never posts a comment twice, a read is retried", async () => {
  let reads = 0;
  mock((m, url) => {
    if (m === "POST") throw new Error("socket closed");
    if (url.includes("git/repositories")) return ++reads === 1 ? new Response("", { status: 503 }) : { value: [] };
    return undefined;
  });
  const c = await client();
  expect((await handleTool(c, "add_comment", { id: 1, text: "hi" })).isError).toBe(true);
  expect(calls.filter((x) => x.method === "POST").length).toBe(1);
  await c.listRepositories();
  expect(reads).toBe(2);
});

test("a work item read after an update is fresh, not the cached one", async () => {
  let title = "old";
  mock((m, url) => {
    if (m === "PATCH") { title = "new"; return item(7, { "System.Title": title }); }
    if (/comments/.test(url)) return { comments: [], totalCount: 0 };
    if (/workitems\/7/.test(url)) return item(7, { "System.Title": title });
    if (/workitems\?/.test(url)) return { value: [item(7, { "System.Title": title })] };
    return undefined;
  });
  const c = await client();
  expect(text(await handleTool(c, "get_work_item", { id: 7 }))).toContain("old");
  await handleTool(c, "update_work_item", { id: 7, title: "new" });
  expect(text(await handleTool(c, "get_work_item", { id: 7 }))).toContain("# #7 new");
});

test("descriptions become clean Markdown, with lists, tables and names intact", () => {
  expect(toMarkdown("<ol><li><p>one<br></p></li><li><div>foo_bar[0]</div></li></ol>")).toBe("1. one\n2. foo_bar[0]");
  expect(toMarkdown("<ul><li>a<ul><li>b</li></ul></li></ul>")).toBe("- a\n  - b");
  expect(toMarkdown("a<br>b &amp;lt; <b>c</b>")).toBe("a\nb &lt; **c**");
});

test("cache: one fetch for parallel callers, nothing kept from before a write, errors not kept", async () => {
  const c = new Cache();
  let n = 0;
  const slow = async () => { const v = ++n; await Bun.sleep(5); return v; };
  expect(await Promise.all([c.getOrFetch("wi:1", 1e4, slow), c.getOrFetch("wi:1", 1e4, slow)])).toEqual([1, 1]);
  c.invalidate("wi:1");
  const early = c.getOrFetch("wi:1", 1e4, slow);
  c.invalidate("wi:1"); // a write lands while the read is on its way
  expect(await early).toBe(2);
  expect(await c.getOrFetch("wi:1", 1e4, slow)).toBe(3);
  await expect(c.getOrFetch("x", 1e4, async () => { throw new Error("no"); })).rejects.toThrow("no");
  expect(await c.getOrFetch("x", 1e4, async () => "yes")).toBe("yes");
  c.invalidate("wi");
  expect(await c.getOrFetch("wi:1", 1e4, slow)).toBe(4);
  for (let i = 0; i < 5; i++) c.set(`big:${i}`, 1e4, "x".repeat(15_000_000));
  expect(await c.getOrFetch("big:0", 1e4, async () => "evicted")).toBe("evicted");
});

test("get_file: a file is one request and paging through it is free, a folder is listed", async () => {
  mock((_m, url) => {
    if (url.endsWith("git/repositories?api-version=7.1")) return { value: [{ id: "r", name: "api" }] };
    if (url.includes("scopePath=/src")) return { value: [{ path: "/src", isFolder: true }, { path: "/src/a.ts" }] };
    if (url.includes("path=/src&")) return Response.json({ message: "Expected a Blob, but it resolved to a Tree" }, { status: 500 });
    if (url.includes("path=/none")) return Response.json({ message: "not found" }, { status: 404 });
    if (url.includes("path=/a.ts")) return { content: "one\r\ntwo\r\nthree" };
    return undefined;
  });
  const c = await client();
  expect(text(await handleTool(c, "get_file", { path: "a.ts", lines: 2 }))).toContain("one\ntwo");
  expect(text(await handleTool(c, "get_file", { path: "a.ts", startLine: 3 }))).toContain("three");
  expect(calls.length).toBe(2);
  expect(text(await handleTool(c, "get_file", { path: "src" }))).toContain("/src/a.ts");
  expect((await handleTool(c, "get_file", { path: "none" })).isError).toBe(true);
});

test("get_pr_diff: one unreadable file does not lose the rest, lockfiles wait until asked for", async () => {
  mock((_m, url) => {
    if (url.includes("/changes?")) return { changeEntries: ["/a.ts", "/sub", "/bun.lock"].map((path) => ({ changeType: "edit", item: { path } })) };
    if (url.includes("/iterations?")) return { value: [{ id: 1, sourceRefCommit: { commitId: "b".repeat(40) }, commonRefCommit: { commitId: "a".repeat(40) } }] };
    if (url.includes("pullrequests/5?")) return { pullRequestId: 5, repository: { id: "r", name: "api" } };
    if (url.includes("path=/sub")) return Response.json({ message: "is a submodule" }, { status: 400 });
    if (url.includes("path=/a.ts")) return { content: url.includes("aaaa") ? "old\n" : "new\n" };
    return undefined;
  });
  const c = await client();
  const out = text(await handleTool(c, "get_pr_diff", { id: 5 }));
  expect(out).toContain("-old\n+new");
  expect(out).toContain("/sub: edit, could not be read");
  expect(out).toContain("/bun.lock (lockfile)");
  const before = calls.length;
  await handleTool(c, "get_pr_diff", { id: 5, path: "a.ts" });
  expect(calls.length - before).toBe(1); // only checks for a new push
});

test("update_pr looks people up first and keeps a vote already given", async () => {
  const A = "11111111-1111-1111-1111-111111111111";
  mock((m, url) => {
    if (m === "PUT") return { displayName: "Sita" };
    if (url.includes("identities")) return { value: [] };
    if (url.includes("pullrequests/5?")) return { pullRequestId: 5, title: "T", repository: { id: "r", name: "api" }, reviewers: [{ id: A, displayName: "Sita", vote: 10 }] };
    return undefined;
  });
  const c = await client();
  expect((await handleTool(c, "update_pr", { id: 5, addReviewers: [A, "typo@x"], requiredReviewers: true })).isError).toBe(true);
  expect(calls.filter((x) => x.method === "PUT")).toEqual([]);
  await handleTool(c, "update_pr", { id: 5, addReviewers: [A], requiredReviewers: true });
  expect(calls.at(-1)!.body).toEqual({ vote: 10, isRequired: true });
  const n = calls.length;
  expect(text(await handleTool(c, "update_pr", { id: 5, addReviewers: [A] }))).toContain("already is a reviewer");
  expect(calls.length).toBe(n + 1);
});

test("get_build downloads only the end of a long log", async () => {
  mock((_m, url) => {
    if (url.includes("/logs?")) return { value: [{ id: 3, lineCount: 9000 }] };
    if (url.includes("/logs/3?")) return new Response("2026-12-24T05:37:42.67Z a\n2026-12-24T05:37:42.67Z b\n");
    return undefined;
  });
  expect(text(await handleTool(await client(), "get_build", { id: 1, logId: 3, tail: 2 }))).toBe("(last 2 of 9000 lines, tail: 0 for all)\na\nb");
  expect(calls.at(-1)!.url).toContain("startLine=8999");
});

test("links use the item's own project, and a long throttle is reported instead of waited out", async () => {
  mock((_m, url) => url.includes("wiql") ? new Response("", { status: 429, headers: { "retry-after": "120" } }) : url.includes("comments") ? { comments: [] } : item(9, { "System.TeamProject": "Other" }));
  const c = await client();
  expect(text(await handleTool(c, "get_work_item", { id: 9 }))).toContain("/contoso/Other/_workitems/edit/9");
  expect(text(await handleTool(c, "list_work_items", {}))).toContain("Try again in 120s");
});

test("a sign-in made in a terminal is picked up without a restart", async () => {
  const session = await AuthSession.load();
  let switched = 0;
  session.onSwitch = () => switched++;
  const save = (o: object) => writeFile(join(home, ".azure-mcp-auth.json"), JSON.stringify({ type: "pat", org: "contoso", project: "Web", ...o }));
  await save({ token: "one" });
  await session.sync();
  expect(session.signedIn).toBe(true);
  mock(() => ({ value: [] }));
  await save({ token: "two" });
  let tries = 0;
  mock(() => (++tries === 1 ? new Response("", { status: 401 }) : { value: [] }));
  await new AzureDevOpsClient(session).listRepositories();
  expect([tries, switched, session.ado.token]).toEqual([2, 2, "two"]);
});

// ── Sign-in ───────────────────────────────────────────────────────────────────

test("a missing browser command resolves false instead of crashing", async () => {
  expect(await openBrowser("http://localhost/x", [["no-such-browser-command", []]])).toBe(false);
  expect(await openBrowser("http://localhost/x", [["no-such-browser-command", []], ["true", []]])).toBe(true);
});

test("browser sign-in: the launcher gets a link without &, Microsoft gets the scope", async () => {
  // Nothing on PATH can open a browser, so the test plays the browser
  process.env["PATH"] = home;
  let redirectUri = "";
  const jwt = `x.${Buffer.from(JSON.stringify({ name: "Sita", upn: "sita@contoso.com" })).toString("base64url")}.x`;
  mock((_m, url, body) => {
    if (!url.includes("/oauth2/v2.0/token")) return undefined;
    const p = Object.fromEntries(new URLSearchParams(body));
    if (p["grant_type"] === "authorization_code") { expect(p["code"]).toBe("the-code"); redirectUri = p["redirect_uri"]!; }
    return { access_token: jwt, expires_in: 3600, refresh_token: "r", scope: "https://graph.microsoft.com/Chat.ReadWrite" };
  });
  const lines: string[] = [];
  const done = signIn({ org: "contoso" }, { interactive: false, log: (l) => lines.push(l), chooseOrg: async (o) => o[0]! });
  while (!lines.some((l) => l.includes("Could not open a browser"))) await Bun.sleep(10);

  const printed = new URL(lines.join("\n").match(/https:\/\/login\S+/)![0]);
  const local = printed.searchParams.get("redirect_uri")!;
  const start = await realFetch(`${local}/start`, { redirect: "manual" });
  expect(start.status).toBe(302);
  const target = new URL(start.headers.get("location")!);
  expect(target.searchParams.get("scope")).toBe("499b84ac-1321-427f-aa17-267ca6975798/.default offline_access");

  expect((await realFetch(`${local}/?code=evil&state=wrong`)).status).toBe(400);
  const callback = `${local}/?code=the-code&state=${target.searchParams.get("state")}`;
  expect((await realFetch(callback)).status).toBe(200);
  await done;
  expect((await realFetch(callback)).status).toBe(200); // the browser loads it again
  expect(redirectUri).toBe(local);
  const saved = JSON.parse(await readFile(join(home, ".azure-mcp-auth.json"), "utf8"));
  expect(saved).toMatchObject({ org: "contoso", displayName: "Sita", refreshToken: "r", teamsScopes: ["Chat.ReadWrite"] });
});

test("sign_in tool: waits, asks for the organization, then reports once", async () => {
  const session = await AuthSession.load();
  let changed = 0, runs = 0;
  const flow = new SignInFlow(session, () => changed++, async (_o, io) => {
    runs++;
    await Bun.sleep(150);
    const org = await io.chooseOrg(["contoso", "fabrikam"]);
    await writeFile(join(home, ".azure-mcp-auth.json"), JSON.stringify({ type: "oauth", org, token: "t" }));
  }, 50);
  expect((await flow.step({})).text).toContain("Waiting for the browser");
  await Bun.sleep(200);
  expect((await flow.step({})).text).toContain("contoso, fabrikam");
  expect((await flow.step({ org: "nope" })).failed).toBe(true);
  let last = await flow.step({ org: "Fabrikam" });
  if (last.text.startsWith("Waiting")) last = await flow.step({});
  expect(last.text).toContain("Signed in to Azure DevOps (fabrikam)");
  expect([runs, changed, session.ado.org]).toEqual([1, 1, "fabrikam"]);
});

// ── The real process ──────────────────────────────────────────────────────────

// cwd is the temp HOME because Bun would load the credentials in this repo's .env
const run = (args: string[], stdin = "") =>
  Bun.spawnSync([process.execPath, "run", join(ROOT, "src/index.ts"), ...args], { cwd: home, env: { HOME: home, PATH: savedEnv["PATH"]! }, stdin: Buffer.from(stdin) });

test("the server starts without credentials and points to sign_in", () => {
  const rpc = (id: number, method: string, params: object = {}) => JSON.stringify({ jsonrpc: "2.0", id, method, params });
  const out = run([], [
    rpc(1, "initialize", { protocolVersion: "2025-06-18", capabilities: {}, clientInfo: { name: "t", version: "1" } }),
    rpc(2, "tools/list"), rpc(3, "tools/call", { name: "list_repos", arguments: {} }), "",
  ].join("\n")).stdout.toString().trim().split("\n").map((l) => JSON.parse(l));
  const names = out.find((m) => m.id === 2).result.tools.map((t: any) => t.name);
  expect(names).toContain("sign_in");
  expect(names.length).toBe(TOOLS.length + 1);
  const refused = out.find((m) => m.id === 3).result;
  expect(refused.isError).toBe(true);
  expect(text(refused)).toContain("sign_in");
});

test("install adds the server, keeps other settings, and leaves a broken config alone", async () => {
  await mkdir(join(home, ".claude"));
  await mkdir(join(home, ".cursor"));
  await writeFile(join(home, ".claude.json"), '{"theme":"dark","mcpServers":{"other":{"command":"x"}}}');
  await writeFile(join(home, ".cursor/mcp.json"), "{ // comment\n}");
  expect(run(["install"]).exitCode).toBe(0);
  const claude = JSON.parse(await readFile(join(home, ".claude.json"), "utf8"));
  expect(claude.theme).toBe("dark");
  expect(Object.keys(claude.mcpServers)).toEqual(["other", "azure"]);
  expect(await readFile(join(home, ".cursor/mcp.json"), "utf8")).toBe("{ // comment\n}");
});
