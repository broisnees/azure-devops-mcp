<img src="https://raw.githubusercontent.com/broisnees/azure-devops-mcp/master/assets/logo.png" alt="Azure DevOps MCP server logo" width="96" height="96">

# Azure DevOps MCP Server with Microsoft Teams

[![npm version](https://img.shields.io/npm/v/azure-board-mcp)](https://www.npmjs.com/package/azure-board-mcp) [![npm downloads](https://img.shields.io/npm/dm/azure-board-mcp)](https://www.npmjs.com/package/azure-board-mcp) [![MIT license](https://img.shields.io/npm/l/azure-board-mcp)](https://www.npmjs.com/package/azure-board-mcp)

**azure-board-mcp** is an MCP (Model Context Protocol) server that connects AI agents to Azure DevOps and Microsoft Teams. Claude Code, Claude Desktop, Cursor, VS Code with GitHub Copilot, and any other MCP client can manage Azure Boards work items and sprints, review Azure Repos pull requests, debug Azure Pipelines builds, and read or send Teams messages.

[![Install in VS Code](https://img.shields.io/badge/VS_Code-Install_Azure_DevOps_MCP-0098FF)](https://vscode.dev/redirect/mcp/install?name=azure&config=%7B%22type%22%3A%22stdio%22%2C%22command%22%3A%22npx%22%2C%22args%22%3A%5B%22-y%22%2C%22azure-board-mcp%40latest%22%5D%7D) [![Install in Cursor](https://img.shields.io/badge/Cursor-Install_Azure_DevOps_MCP-000000)](https://cursor.com/en/install-mcp?name=azure&config=eyJjb21tYW5kIjoibnB4IiwiYXJncyI6WyIteSIsImF6dXJlLWJvYXJkLW1jcEBsYXRlc3QiXX0%3D)

- **One sign-in, no PAT:** a Microsoft browser sign-in covers Azure DevOps and Teams. A PAT works too.
- **One command to install:** `npx azure-board-mcp install` sets up the editors it finds.
- **52 tools:** 35 for Azure DevOps and 17 for Teams.
- **Runs locally:** it talks from your machine straight to Microsoft's APIs. No server of mine sits in between.

---

**Contents:** [Quick start](#quick-start) · [Example prompts](#what-to-ask-your-ai-agent) · [Sign in](#sign-in-to-azure-devops-and-teams) · [Editor setup](#set-up-claude-code-cursor-vs-code-codex-and-more) · [Tools](#tools-35-for-azure-devops-17-for-microsoft-teams) · [Troubleshooting](#troubleshooting) · [FAQ](#faq) · [Changelog](https://github.com/broisnees/azure-devops-mcp/blob/master/CHANGELOG.md)

---

## Quick start

Needs Node.js 18 or newer.

```bash
npx azure-board-mcp install
```

Restart the editor and ask it to sign in to Azure DevOps. The `sign_in` tool opens the browser. To do it from a terminal instead, run `npx azure-board-mcp authenticate`.

On first use the AI asks which Azure DevOps project to work on and remembers it.

---

## What to ask your AI agent

**Azure Boards**
- "What are my open work items this sprint?"
- "Create a bug for the login crash, assign it to me, and link it to #1234."
- "Summarize ticket #1234 with its comments and history."

**Azure Repos and pull requests**
- "Review pull request 567 and comment on anything risky."
- "Which pull requests are waiting for my review?"
- "Open a PR from my branch to main and link the work item."

**Azure Pipelines**
- "Why did the last build fail?"
- "Run the deploy pipeline on main."

**Microsoft Teams**
- "Read this thread and draft a reply: *(Teams link)*"
- "Tell priya@example.com that the build is fixed."
- "Who mentioned me today?"

---

## Sign in to Azure DevOps and Teams

### Browser sign-in (default)

```bash
npx azure-board-mcp authenticate
```

Opens the browser for Microsoft sign-in, then lists the organizations to pick from. There is no Azure app to set up: a shared registration is built into the package.

The same sign-in covers Azure DevOps and Teams, and renews itself. If the account approved the app before it had Teams permissions, the browser opens a second time to approve them. Azure DevOps is saved first, so it works even if Teams is blocked by an admin.

- `--device-code` prints a short code to enter on any other device. Use it on servers, in containers, and over SSH.
- `--no-teams` signs in to Azure DevOps only.
- `--read-only` hides the Teams tools that send, edit, or delete. It does not restrict Azure DevOps tools.

### PAT: Personal Access Token

For headless / CI environments or orgs that block third-party OAuth. A PAT only covers Azure DevOps, so the Teams tools stay hidden:

```bash
npx azure-board-mcp authenticate --pat
```

Create a PAT at `https://dev.azure.com/{org}/_usersSettings/tokens` with scopes: **Work Items (Read & Write)**, **Build (Read)**, **Code (Read)**.

---

## Set up Claude Code, Cursor, VS Code, Codex, and more

### Option A: automatic (recommended)

```bash
npx azure-board-mcp install
```

Detects and configures Claude Code, Cursor, VS Code, and Claude Desktop automatically.

### Option B: manual

**Claude Code** (`~/.claude.json`, or run `claude mcp add azure -s user -- npx -y azure-board-mcp@latest`):
```json
{
  "mcpServers": {
    "azure": {
      "command": "npx",
      "args": ["-y", "azure-board-mcp@latest"]
    }
  }
}
```

**Cursor** (`~/.cursor/mcp.json`):
```json
{
  "mcpServers": {
    "azure": {
      "command": "npx",
      "args": ["-y", "azure-board-mcp@latest"]
    }
  }
}
```

**VS Code** (User `mcp.json`, open it with "MCP: Open User Configuration"):
```json
{
  "servers": {
    "azure": {
      "type": "stdio",
      "command": "npx",
      "args": ["-y", "azure-board-mcp@latest"]
    }
  }
}
```

**Claude Desktop** (`claude_desktop_config.json`):
```json
{
  "mcpServers": {
    "azure": {
      "command": "npx",
      "args": ["-y", "azure-board-mcp@latest"]
    }
  }
}
```

**OpenAI Codex CLI** (`~/.codex/config.toml`):
```toml
[mcp_servers.azure]
command = "npx"
args = ["-y", "azure-board-mcp@latest"]
```

**Windsurf** (`~/.codeium/windsurf/mcp_config.json`) and **Gemini CLI** (`~/.gemini/settings.json`) take the same JSON as Cursor.

---

## Claude Code skill

Install a skill so Claude automatically knows when to use this MCP:

```bash
npx azure-board-mcp skills
```

This installs `~/.claude/skills/azure-board-mcp/SKILL.md`. After restarting Claude Code, it will proactively use Azure DevOps tools whenever you ask about tasks, sprints, PRs, builds, etc.

---

## CLI reference

```
npx azure-board-mcp <command>

COMMANDS
  install               Auto-configure MCP in detected editors
  skills                Install the Claude Code skill
  authenticate          Browser OAuth sign-in (Azure DevOps + Teams)
  authenticate --pat    Personal Access Token sign-in
  check                 Validate stored credentials
  logout                Clear stored credentials
  help                  Show help

AUTHENTICATE FLAGS
  --pat                 Use PAT instead of browser OAuth
  --device-code         Sign in from another device (servers, containers, SSH)
  --read-only           Hide the Teams tools that send, edit or delete
  --no-teams            Sign in to Azure DevOps only
  --client-id <id>      Use your own Azure AD app
  --tenant-id <id>      Specify tenant (single-tenant apps only)
```

---

## Tools: 35 for Azure DevOps, 17 for Microsoft Teams

- Names work everywhere: repos, pipelines, teams, and projects, or a unique part of the name. `me` works for people.
- Lists are pages. When there is more, the result says which `skip` to pass next.
- An unknown or missing argument is an error that lists what the tool takes. Nothing is ignored silently.
- Tool names from 1.x that were merged into others, such as `get_build_logs` and `list_comments`, still work when called.

### Sign-in and project
| Tool | When to use |
|---|---|
| `sign_in` | Sign in or renew it, turn on Teams. `deviceCode` for machines without a browser |
| `auth_status` | Which account and project are active, and whether Teams is on |
| `switch_project` | Change the active project, or list the available ones |

### Azure Boards: work items
| Tool | When to use |
|---|---|
| `list_work_items` | My tasks, sprint items, children of a ticket. State, type, person, and keyword filters combine |
| `get_work_item` | One ticket with every field, comments, links, and PRs. `history` adds who changed what |
| `create_work_item` / `update_work_item` | Create, close, reassign, re-parent, move sprint, set any field. Markdown works |
| `add_comment` / `delete_comment` | Add, edit (`commentId`), or delete a comment |
| `link_work_items` | Parent, child, related, or dependency links |
| `delete_work_item` | Move to the Recycle Bin, or destroy |
| `query_wiql` | Custom WIQL |

### Azure Boards: sprints, backlogs, and teams
| Tool | When to use |
|---|---|
| `get_sprint` | Current sprint dates and capacity, or `all` sprints |
| `get_backlog` / `get_board` | Backlog in rank order. Board columns, states, and WIP limits |
| `list_team_members` | Who is on a team |
| `list_paths` | Area and sprint paths, ready to pass to create or update |

### Azure Repos and pull requests
| Tool | When to use |
|---|---|
| `list_repos` / `list_branches` / `list_commits` | Browse repos |
| `get_file` | Read a file, or part of it with `startLine` and `lines`. A folder path lists it |
| `list_pull_requests` | Filter by repo, status, author, or reviewer |
| `get_pull_request` | Description, votes, linked work items, changed files, open threads |
| `get_pr_diff` | The code changes as a unified diff, all of them or one `path` |
| `create_pr` / `update_pr` | Open, edit, set reviewers, complete, auto-complete, abandon, reactivate |
| `add_pr_comment` / `vote_pr` | Comment on the PR or a line, reply, resolve a thread, vote |

### Azure Pipelines and releases
| Tool | When to use |
|---|---|
| `list_pipelines` / `list_builds` | Find a pipeline, see recent runs |
| `get_build` | What failed and why. Without an ID it takes the latest failure. `step` picks a log, `tail: 0` gives all of it (default: last 200 lines) |
| `run_pipeline` / `cancel_build` | Start or stop a run |
| `list_releases` / `create_release` | Classic releases |

### Microsoft Teams

New in 2.0. If something is off in your tenant, please [open an issue](https://github.com/broisnees/azure-devops-mcp/issues).

- **Links work everywhere.** Use "Copy link" in Teams on a channel, post, reply, or chat and pass it as `link`. Both `teams.microsoft.com` and `teams.cloud.microsoft` are fine. Sending to a post or reply link answers in that thread.
- **To a person:** `to` takes an email or an exact full name and uses our 1:1 chat. If a name is partial or two people share it, nothing is sent and the error lists the candidates with their emails.
- Every send reports who or what it reached.

| Tool | When to use |
|---|---|
| `teams_list_chats` | Find a chat by person or topic, most recent first |
| `teams_list_teams` / `teams_list_channels` | Find a team and its channels |
| `teams_list_members` | Who is in a team or chat |
| `teams_get_messages` | Read a chat or channel. A link to a post reads its whole thread |
| `teams_search_messages` | Search every chat and channel, KQL supported |
| `teams_my_mentions` | Recent messages that @mention me |
| `teams_search_users` / `teams_get_user` | Look people up |
| `teams_download_images` | View or save images pasted into a message |
| `teams_send_message` | Send to a person (`to`), chat, or channel, or reply in a thread. Markdown, @mentions, inline images |
| `teams_send_file` | Upload a local file and post it, to the same targets |
| `teams_update_message` / `teams_delete_message` | Edit or delete a message I sent |
| `teams_react` | Add or remove a reaction |
| `teams_create_chat` / `teams_add_chat_members` | Open a 1:1 or group chat, add people |

---

## Environment variables

Override stored credentials, useful for CI/Docker:

```bash
AZURE_ORG=my-org
AZURE_PROJECT=my-project
AZURE_PAT=my-pat        # PAT auth
AUTH_TOKEN=my-token     # OAuth bearer token
```

These replace the stored credentials for Azure DevOps only. Teams keeps using the stored browser sign-in, so both can be active at once. To run everything on the one sign-in, remove them from the MCP config.

---

## Using your own Azure AD app

By default everyone shares the built-in app registration. If your org blocks it, or you need full control:

**1. Register the app**

1. [Azure Portal → App registrations → New registration](https://portal.azure.com/#blade/Microsoft_AAD_RegisteredApps)
2. Name: anything (e.g. `azure-board-mcp`)
3. Supported account types: **"Any organizational directory"** (multitenant) or **"My organization only"**
4. Click **Register**

**2. Configure it**

In **Authentication**:
1. **Add a platform → Mobile and desktop applications** → check `http://localhost` → Configure
2. **Allow public client flows → Yes → Save**

In **API permissions**:
1. Add a permission → **APIs my organization uses** → search `Azure DevOps`
2. Select **`user_impersonation`** (delegated) → Add
3. For Teams, add these delegated **Microsoft Graph** permissions: `User.Read`, `User.ReadBasic.All`, `Team.ReadBasic.All`, `Channel.ReadBasic.All`, `TeamMember.Read.All`, `ChannelMessage.Read.All`, `ChannelMessage.Send`, `ChannelMessage.ReadWrite`, `Chat.ReadWrite`, `Files.ReadWrite.All`
4. Click **Grant admin consent**. `TeamMember.Read.All`, `ChannelMessage.Read.All`, and `ChannelMessage.ReadWrite` need it. For the rest it only skips the per-user prompt.

**3. Use it**

```bash
npx azure-board-mcp authenticate --client-id <your-app-id>

# Single-tenant:
npx azure-board-mcp authenticate --client-id <your-app-id> --tenant-id <your-tenant-id>
```

**For org admins**: pre-approve for everyone in your org:

```
https://login.microsoftonline.com/{tenant-id}/adminconsent
  ?client_id=e2ba32e7-6d24-4919-ba7b-37199c495247
  &redirect_uri=http://localhost
```

---

## Troubleshooting

| Problem | Fix |
|---|---|
| The `azure` server does not show up in the editor | Restart the editor after `install`, and check that `node --version` is 18 or newer |
| Credentials are expired or rejected (401) | Ask the agent to call `sign_in`, or run `npx azure-board-mcp authenticate`. `npx azure-board-mcp check` tests what is stored |
| No permission (403) | The account cannot reach that project or resource. `auth_status` shows what it can reach. For a PAT, check its scopes |
| Teams tools are missing | They need the browser sign-in. A PAT or `--no-teams` leaves them out, and so does an admin who has not approved the Teams permissions |
| "Need admin approval" during sign-in | An admin can [approve the app for the organization](#using-your-own-azure-ad-app), or sign in with `--no-teams` or a PAT |
| No browser on the machine | `npx azure-board-mcp authenticate --device-code` |
| `AADSTS900144` or `spawn xdg-open ENOENT` | Bugs in 1.7.0, fixed in 2.0. Run `npx azure-board-mcp@latest authenticate` |
| The wrong project is used | Ask the agent to switch projects. It calls `switch_project` |

---

## FAQ

### What is an Azure DevOps MCP server?
A small program that gives an AI agent tools for Azure DevOps through the [Model Context Protocol](https://modelcontextprotocol.io). The agent can then read a work item, a pull request, or a build log itself instead of having it pasted in.

### How is this different from Microsoft's Azure DevOps MCP server?
Microsoft has [its own server](https://github.com/microsoft/azure-devops-mcp), hosted or local, and it covers areas this one does not, such as wikis, test plans, and Advanced Security. This one adds Microsoft Teams on the same sign-in, so an agent can go from a failed build or a work item to the Teams thread about it. If wikis or test plans matter more than Teams, use Microsoft's.

### How do I connect Claude Code to Azure DevOps?
Run `npx azure-board-mcp install`, restart Claude Code, and ask it to sign in. Cursor, VS Code, and Claude Desktop work the same way.

### How do I use Azure DevOps with GitHub Copilot in VS Code?
Install the server with the VS Code button at the top or `npx azure-board-mcp install`, open Copilot Chat in agent mode, and ask about your work items or pull requests.

### Can an AI agent review Azure DevOps pull requests?
Yes. `get_pull_request` gives it the description, linked work items, and open threads, `get_pr_diff` the code changes, and `add_pr_comment` lets it comment on a line. It can vote too.

### Can it find out why an Azure Pipelines build failed?
Yes. `get_build` without an ID takes the latest failure and returns the failed steps with the end of their logs.

### Can an AI agent send Microsoft Teams messages with this?
Yes, as you, through your own sign-in. It can message a person, post in a channel, or reply in a thread from a Teams link. Sign in with `--read-only` to hide every Teams tool that sends, edits, or deletes.

### Do I need a personal access token?
No. The default is a Microsoft browser sign-in. Use a PAT for CI, or when your organization blocks third-party apps.

### Can I use it for Azure DevOps without Teams?
Yes. Sign in with `--no-teams`, or with a PAT, and the Teams tools stay hidden.

### Does it work over SSH, in WSL, or in a container?
Yes. `npx azure-board-mcp authenticate --device-code` prints a code to enter on any other device.

### Where are my credentials stored?
In `~/.azure-mcp-auth.json` on your machine, readable only by your user on Linux and macOS. `npx azure-board-mcp logout` deletes the file.

### Does it support Azure DevOps Server (on-premises)?
No. It works with Azure DevOps Services at `dev.azure.com`.

---

## License

[MIT](https://github.com/broisnees/azure-devops-mcp/blob/master/LICENSE). Teams support is adapted from [floriscornel/teams-mcp](https://github.com/floriscornel/teams-mcp) (MIT). Its license is in `THIRD_PARTY_NOTICES.md`, included in this package.

This is an independent project, not affiliated with or endorsed by Microsoft. Azure DevOps and Microsoft Teams are trademarks of Microsoft.
