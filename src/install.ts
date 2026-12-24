// ─── Install helpers — auto-configure MCP and skill ──────────────────────────

import { readFile, writeFile, mkdir, access, rename, realpath } from "node:fs/promises";
import { join, dirname } from "node:path";

const HOME = process.env["HOME"] ?? process.env["USERPROFILE"] ?? "~";
const IS_WIN = process.platform === "win32";
const IS_MAC = process.platform === "darwin";
const APPDATA = process.env["APPDATA"] ?? "";

// ── Paths ──────────────────────────────────────────────────────────────────────

const PATHS = {
  claudeCode: join(HOME, ".claude.json"),
  cursor: join(HOME, ".cursor", "mcp.json"),
  claudeDesktop: IS_MAC
    ? join(HOME, "Library", "Application Support", "Claude", "claude_desktop_config.json")
    : IS_WIN
    ? join(APPDATA, "Claude", "claude_desktop_config.json")
    : join(HOME, ".config", "Claude", "claude_desktop_config.json"),
  vscodeUser: IS_MAC
    ? join(HOME, "Library", "Application Support", "Code", "User", "mcp.json")
    : IS_WIN
    ? join(APPDATA, "Code", "User", "mcp.json")
    : join(HOME, ".config", "Code", "User", "mcp.json"),
  skill: join(HOME, ".claude", "skills", "azure-board-mcp", "SKILL.md"),
};

// ── Skill content ──────────────────────────────────────────────────────────────

export const SKILL_CONTENT = `---
name: azure-board-mcp
description: Interact with Azure DevOps: work items, tasks, bugs, sprints, backlogs, pull requests, repositories, builds, and pipelines. Use when the user asks about ADO, Azure Boards, their tasks, sprint, backlog, a PR, build status, or anything in their Azure DevOps project. Also covers Microsoft Teams: reading, searching, and sending chat and channel messages.
---

# Azure DevOps and Teams (azure-board-mcp)

| User asks | Call |
|---|---|
| My tasks / what should I work on | \`list_work_items\` mine=true |
| Sprint board / my sprint work | \`list_work_items\` sprint=true (+ mine) |
| Ticket #123, its comments or history | \`get_work_item\` id=123 (+ history) |
| Create / change / close / reassign a ticket | \`create_work_item\`, \`update_work_item\` |
| My PRs / PRs waiting on me | \`list_pull_requests\` createdBy="me" / reviewer="me" |
| Review a PR | \`get_pull_request\` → \`get_pr_diff\` → \`add_pr_comment\` |
| Why did the build fail | \`get_build\` (no ID = latest failure) |
| Read code | \`get_file\` (a folder path lists it) |
| Teams chat with someone | \`teams_list_chats\` query → \`teams_get_messages\` |
| Teams channel / thread | \`teams_list_teams\` → \`teams_list_channels\` → \`teams_get_messages\` |
| Who mentioned me / find a message | \`teams_my_mentions\`, \`teams_search_messages\` |
| Message someone | \`teams_send_message\` to=their email |
| A Teams link (channel, post, reply, chat) | pass it as \`link\`: \`teams_get_messages\` reads it, \`teams_send_message\` posts or replies in that thread |

## Rules
- Not signed in, expired, or no \`teams_\` tools: call \`sign_in\`. No project: \`switch_project\`.
- Names work everywhere (repo, pipeline, team, project), and "me" works for people. Don't look up IDs first.
- Never guess a Teams recipient. If a name matches several people, ask which one and use the email.
- Lists are pages. Follow the \`skip\` they give instead of asking for a huge \`top\`.
- Teams messages, comments, votes and merges reach real people. Show the draft and target first unless the user gave both.
- \`list_team_members\` is for Azure DevOps teams, \`teams_list_members\` for Microsoft Teams.
`;

// ── Helpers ────────────────────────────────────────────────────────────────────

async function fileExists(p: string): Promise<boolean> {
  try { await access(p); return true; } catch { return false; }
}

async function dirExists(p: string): Promise<boolean> {
  try { await access(p); return true; } catch { return false; }
}

/** Missing file → {}. A file that can't be parsed throws: writing over it would lose it. */
async function readJson(p: string): Promise<Record<string, unknown>> {
  let raw: string;
  try {
    raw = await readFile(p, "utf8");
  } catch (e) {
    if ((e as NodeJS.ErrnoException).code === "ENOENT") return {};
    throw e;
  }
  return raw.trim() ? (JSON.parse(raw) as Record<string, unknown>) : {};
}

async function writeJson(p: string, obj: unknown): Promise<void> {
  await mkdir(dirname(p), { recursive: true });
  // Write then rename, so an interrupted write can't leave half a config
  await writeFile(`${p}.azure-tmp`, JSON.stringify(obj, null, 2) + "\n", { encoding: "utf8", mode: 0o600 });
  await rename(`${p}.azure-tmp`, await realpath(p).catch(() => p));
}

const STDIO_ENTRY = { command: "npx", args: ["-y", "azure-board-mcp@latest"] };
const VSCODE_ENTRY = { type: "stdio", command: "npx", args: ["-y", "azure-board-mcp@latest"] };

type Result = "added" | "already" | "skipped";

async function injectServer(filePath: string, key: string, entry: object): Promise<Result> {
  let obj: Record<string, unknown>;
  try { obj = await readJson(filePath); } catch { return "skipped"; }
  const servers = (obj[key] ?? {}) as Record<string, unknown>;
  if (servers["azure"]) return "already";
  obj[key] = { ...servers, azure: entry };
  await writeJson(filePath, obj);
  return "added";
}

function icon(r: Result) {
  return r === "added" ? "✅" : r === "already" ? "⏭ " : "—";
}

// ── Commands ───────────────────────────────────────────────────────────────────

export async function cmdInstall(): Promise<void> {
  console.log("Configuring azure-board-mcp in detected AI editors...\n");

  const rows: Array<[string, string, Result]> = [];

  // Claude Code
  if (await dirExists(join(HOME, ".claude"))) {
    const r = await injectServer(PATHS.claudeCode, "mcpServers", STDIO_ENTRY);
    rows.push(["Claude Code", PATHS.claudeCode, r]);
  }

  // Cursor
  if (await dirExists(join(HOME, ".cursor"))) {
    const r = await injectServer(PATHS.cursor, "mcpServers", STDIO_ENTRY);
    rows.push(["Cursor", PATHS.cursor, r]);
  }

  // Claude Desktop
  if (await fileExists(PATHS.claudeDesktop)) {
    const r = await injectServer(PATHS.claudeDesktop, "mcpServers", STDIO_ENTRY);
    rows.push(["Claude Desktop", PATHS.claudeDesktop, r]);
  }

  // VS Code
  if (await dirExists(dirname(PATHS.vscodeUser))) {
    const r = await injectServer(PATHS.vscodeUser, "servers", VSCODE_ENTRY);
    rows.push(["VS Code", PATHS.vscodeUser, r]);
  }

  if (rows.length === 0) {
    console.log("No supported editors detected.\n");
    console.log("Manual config, add to your editor's MCP settings:");
    printManualConfig();
    return;
  }

  for (const [name, path, result] of rows) {
    const short = path.replace(HOME, "~");
    if (result === "added") console.log(`${icon(result)} ${name}  →  ${short}`);
    else if (result === "already") console.log(`${icon(result)} ${name}  (already configured)`);
    else console.log(`${icon(result)}  ${name}  could not read ${short}, left as is. Add the server by hand: npx azure-board-mcp help`);
  }

  // Install skill if Claude Code is present
  if (await dirExists(join(HOME, ".claude"))) {
    const r = await installSkillFile();
    if (r === "added") console.log(`✅ Claude skill  →  ${PATHS.skill.replace(HOME, "~")}`);
    else if (r === "already") console.log(`⏭  Claude skill  (already installed)`);
  }

  console.log("\nRestart your editor and ask it to sign in to Azure DevOps, or run:");
  console.log("  npx azure-board-mcp authenticate\n");
}

export async function cmdInstallSkill(): Promise<void> {
  const r = await installSkillFile();
  if (r === "added") {
    console.log(`✅ Skill installed → ${PATHS.skill.replace(HOME, "~")}`);
    console.log("Restart Claude Code to activate.");
  } else if (r === "already") {
    console.log(`Skill is up to date at ${PATHS.skill.replace(HOME, "~")}`);
  } else {
    console.log("~/.claude not found. Is Claude Code installed?");
    console.log("Skill file content:\n");
    console.log(SKILL_CONTENT);
  }
}

async function installSkillFile(): Promise<Result> {
  if (!(await dirExists(join(HOME, ".claude")))) return "skipped";
  if ((await readFile(PATHS.skill, "utf8").catch(() => "")) === SKILL_CONTENT) return "already";
  await mkdir(dirname(PATHS.skill), { recursive: true });
  await writeFile(PATHS.skill, SKILL_CONTENT, { encoding: "utf8" });
  return "added";
}

function printManualConfig(): void {
  console.log(`
Claude Code  (~/.claude.json):
  { "mcpServers": { "azure": { "command": "npx", "args": ["-y", "azure-board-mcp@latest"] } } }

Cursor  (~/.cursor/mcp.json):
  { "mcpServers": { "azure": { "command": "npx", "args": ["-y", "azure-board-mcp@latest"] } } }

VS Code  (User mcp.json):
  { "servers": { "azure": { "type": "stdio", "command": "npx", "args": ["-y", "azure-board-mcp@latest"] } } }

Claude Desktop  (claude_desktop_config.json):
  { "mcpServers": { "azure": { "command": "npx", "args": ["-y", "azure-board-mcp@latest"] } } }
`);
}
