# Changelog

## 2.0.4

- README: added a logo.

## 2.0.3

- Fixed: the browser could end on "This site can't be reached" after a sign-in that worked, when it loaded the redirect twice.

## 2.0.2

- The repo is now `broisnees/azure-devops-mcp`. Old links redirect.
- README: troubleshooting table, how this compares to Microsoft's server, answers on pull request reviews and failed builds.

## 2.0.1

- README: one-click install for VS Code and Cursor, setup for Codex, Windsurf, and Gemini CLI, more answers in the FAQ.

## 2.0.0

### Added
- Microsoft Teams: 17 tools for chats, channels, threads, files, and search, on the same sign-in as Azure DevOps.
- Teams links as targets, and `to` for messaging a person by email or exact full name.
- `sign_in` tool, so an agent can start the sign-in, and `--device-code` for machines without a browser.
- `get_pr_diff` shows the code changes of a pull request.

### Changed
- 43 Azure DevOps tools became 34. The old names still work when called.
- `get_build` returns the last 200 lines of each log. Pass `tail: 0` for all of it.
- `list_branches` has pages and search.
- Wrong or missing arguments are errors that list what the tool takes.
- Connections stay open between calls, and content that can't change is cached.

### Fixed
- Windows sign-in failing with `AADSTS900144` because the link was cut at the first `&`.
- `spawn xdg-open ENOENT` crash on machines without a browser.
- `get_sprint` crash, and list filters that cancelled each other out.
- Old data after an update, and comments posted twice after a dropped connection.
- `install` overwriting VS Code settings it could not parse.
