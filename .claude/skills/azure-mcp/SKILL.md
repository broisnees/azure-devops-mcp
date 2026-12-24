---
name: azure-mcp
description: Configure and use the Azure DevOps MCP server (azure-board-mcp) with Claude Code. Use when working with Azure DevOps work items, sprints, builds, pull requests, pipelines, taskboard, backlog, bugs, or when the user mentions Azure Boards, ADO, WIQL, or Azure DevOps.
---

# Azure DevOps and Teams (azure-board-mcp)

| User asks | Call |
|---|---|
| My tasks / what should I work on | `list_work_items` mine=true |
| Sprint board / my sprint work | `list_work_items` sprint=true (+ mine) |
| Ticket #123, its comments or history | `get_work_item` id=123 (+ history) |
| Create / change / close / reassign a ticket | `create_work_item`, `update_work_item` |
| My PRs / PRs waiting on me | `list_pull_requests` createdBy="me" / reviewer="me" |
| Review a PR | `get_pull_request` → `get_pr_diff` → `add_pr_comment` |
| Why did the build fail | `get_build` (no ID = latest failure) |
| Read code | `get_file` (a folder path lists it) |
| Teams chat with someone | `teams_list_chats` query → `teams_get_messages` |
| Teams channel / thread | `teams_list_teams` → `teams_list_channels` → `teams_get_messages` |
| Who mentioned me / find a message | `teams_my_mentions`, `teams_search_messages` |
| Message someone | `teams_send_message` to=their email |
| A Teams link (channel, post, reply, chat) | pass it as `link`: `teams_get_messages` reads it, `teams_send_message` posts or replies in that thread |

## Rules
- Not signed in, expired, or no `teams_` tools: call `sign_in`. No project: `switch_project`.
- Names work everywhere (repo, pipeline, team, project), and "me" works for people. Don't look up IDs first.
- Never guess a Teams recipient. If a name matches several people, ask which one and use the email.
- Lists are pages. Follow the `skip` they give instead of asking for a huge `top`.
- Teams messages, comments, votes and merges reach real people. Show the draft and target first unless the user gave both.
- `list_team_members` is for Azure DevOps teams, `teams_list_members` for Microsoft Teams.

## Setup

```bash
npx azure-board-mcp install        # add it to Claude Code, Cursor, VS Code, Claude Desktop
npx azure-board-mcp authenticate   # or let the agent call sign_in
npx azure-board-mcp check          # is the stored sign-in good?
```

- `--device-code` signs in from another device, for servers and containers. `--pat` covers Azure DevOps only.
- The sign-in is stored in `~/.azure-mcp-auth.json`. `AZURE_ORG`, `AZURE_PROJECT`, and `AZURE_PAT` override it for Azure DevOps. Teams always uses the browser sign-in.
