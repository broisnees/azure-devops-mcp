// ─── MCP Tool definitions & handlers ─────────────────────────────────────────

import { createTwoFilesPatch } from "diff";
import type { Tool, CallToolResult } from "@modelcontextprotocol/sdk/types.js";
import { LIST_FIELDS, type AzureDevOpsClient, type BuildTimeline, type PullRequestThread, type WorkItem } from "./client.ts";
import { markdownToHtml, toMarkdown } from "./teams-format.ts";
import { ApiError, err, ok, pick, type Args } from "./tool.ts";

// ═════════════════════════════════════════════════════════════════════════════
// Helpers
// ═════════════════════════════════════════════════════════════════════════════

export function fail(e: unknown): CallToolResult {
  const msg = e instanceof Error ? e.message : String(e);
  let hint = "";
  if (e instanceof ApiError) {
    if (e.status === 401) hint = "\n\nHint: the credentials are expired or wrong. Call sign_in to renew them.";
    if (e.status === 403) hint = "\n\nHint: no permission. auth_status shows what this account can reach.";
    if (e.status === 404) hint = "\n\nHint: not found in this project. Check the ID, or switch_project if it lives elsewhere.";
  }
  return err(`Error: ${msg}${hint}`);
}

/** Rich text field or comment as Markdown. Plain text keeps its line breaks. */
function stripHtml(value: string): string {
  return /<\/?[a-z][^>]*>/i.test(value) ? toMarkdown(value) : value.trim();
}

/** Extract img src URLs from HTML, capped to avoid huge payloads. */
function extractImageUrls(html: string, max = 8): string[] {
  const urls: string[] = [];
  const re = /<img[^>]+src="([^"]+)"/gi;
  let m: RegExpExecArray | null;
  while ((m = re.exec(html)) !== null && urls.length < max) {
    const src = m[1]!;
    if (src.startsWith("data:")) continue; // already inline, skip
    urls.push(src);
  }
  return urls;
}

// Compact one-line summary used in list views
function fmtWI(wi: WorkItem): string {
  const f = wi.fields;
  const pts = f["Microsoft.VSTS.Scheduling.StoryPoints"];
  const pri = f["Microsoft.VSTS.Common.Priority"];
  const meta = [
    (f["System.AssignedTo"] as { displayName?: string } | undefined)?.displayName ?? "unassigned",
    String(f["System.IterationPath"] ?? "").split("\\").pop(),
    pts != null ? `${pts}pts` : null,
    pri != null ? `P${pri}` : null,
  ].filter(Boolean).join(" · ");
  return `#${wi.id} [${f["System.WorkItemType"]}/${f["System.State"]}] ${f["System.Title"]} (${meta})`;
}

// Full detail view — used by get_work_item
// Rich text fields rendered as their own sections; anything else long or HTML lands under "Other Fields"
const RICH_FIELDS: Record<string, string> = {
  "System.Description": "Description",
  "Microsoft.VSTS.Common.AcceptanceCriteria": "Acceptance Criteria",
  "Microsoft.VSTS.TCM.ReproSteps": "Repro Steps",
  "Microsoft.VSTS.TCM.SystemInfo": "System Info",
};

function fmtWIFull(
  wi: WorkItem,
  comments: Array<{ id: number; createdBy: { displayName: string }; createdDate: string; text: string }>,
  linked: Map<number, WorkItem>,
  url: string,
): string {
  const f = wi.fields;
  const dn = (key: string) =>
    (f[key] as { displayName?: string } | undefined)?.displayName ?? "";

  const section = (title: string, body: string) =>
    body.trim() ? `\n## ${title}\n${body.trim()}` : "";

  // Only include non-empty core fields
  const row = (label: string, val: unknown) =>
    val != null && val !== "" && val !== 0 ? `${label}: ${val}` : "";

  const core = [
    `# #${wi.id} ${f["System.Title"]}`,
    url,
    row("Type",    f["System.WorkItemType"]),
    row("State",   f["System.State"]),
    row("Priority", f["Microsoft.VSTS.Common.Priority"]),
    row("Assigned", dn("System.AssignedTo")),
    row("Area",    f["System.AreaPath"]),
    row("Sprint",  f["System.IterationPath"]),
    row("Tags",    f["System.Tags"]),
    row("Points",  f["Microsoft.VSTS.Scheduling.StoryPoints"]),
    row("Remaining", f["Microsoft.VSTS.Scheduling.RemainingWork"] != null ? `${f["Microsoft.VSTS.Scheduling.RemainingWork"]}h` : null),
    row("Estimate",  f["Microsoft.VSTS.Scheduling.OriginalEstimate"] != null ? `${f["Microsoft.VSTS.Scheduling.OriginalEstimate"]}h` : null),
    row("Completed", f["Microsoft.VSTS.Scheduling.CompletedWork"] != null ? `${f["Microsoft.VSTS.Scheduling.CompletedWork"]}h` : null),
    `Created: ${dn("System.CreatedBy")} · ${String(f["System.CreatedDate"] ?? "").slice(0, 10)}`,
    `Updated: ${dn("System.ChangedBy")} · ${String(f["System.ChangedDate"] ?? "").slice(0, 10)}`,
  ].filter(Boolean).join("\n");

  // ── Rich text fields (full text, never truncated) ─────────────────────────
  const rich = (key: string) => (f[key] ? stripHtml(String(f[key])) : "");

  // Custom fields (e.g. Definition of Done) and other long text the core view doesn't cover
  const extra = Object.entries(f)
    .filter(([key, val]) =>
      !(key in RICH_FIELDS) &&
      typeof val === "string" &&
      (key.startsWith("Custom.") || /<\/?[a-z][^>]*>/i.test(val) || val.length > 200),
    )
    .map(([key, val]) => `### ${key.split(".").pop()}\n${stripHtml(String(val))}`)
    .join("\n\n");

  // ── Relations ─────────────────────────────────────────────────────────────
  type Rel = { rel: string; url: string; attributes: Record<string, unknown> };
  const rels: Rel[] = (wi.relations ?? []) as Rel[];

  const wiIdFromUrl = (url: string) => url.split("/").pop() ?? url;

  const parents = rels.filter((r) => r.rel === "System.LinkTypes.Hierarchy-Reverse");
  const children = rels.filter((r) => r.rel === "System.LinkTypes.Hierarchy-Forward");
  const related = rels.filter((r) => r.rel === "System.LinkTypes.Related");
  const deps = rels.filter(
    (r) =>
      r.rel === "System.LinkTypes.Dependency-Forward" ||
      r.rel === "System.LinkTypes.Dependency-Reverse",
  );
  const artifacts = rels.filter((r) => r.rel === "ArtifactLink");
  const prs = artifacts.filter((r) => String(r.attributes["name"] ?? "").toLowerCase().includes("pull request"));
  const commits = artifacts.filter((r) => String(r.attributes["name"] ?? "").toLowerCase().includes("commit"));
  const builds = artifacts.filter((r) => String(r.attributes["name"] ?? "").toLowerCase().includes("build"));

  const fmtArtifact = (r: Rel) => {
    const name = String(r.attributes["name"] ?? "");
    const comment = String(r.attributes["comment"] ?? "");
    // vstfs:///Git/PullRequestId/{project}%2F{repo}%2F{id}: only the last part means anything here
    const id = decodeURIComponent(r.url).split("/").pop();
    return `  • ${name}  id:${id}${comment ? `  "${comment}"` : ""}`;
  };

  const line = (label: string, r: Rel) => {
    const id = Number(wiIdFromUrl(r.url));
    const item = linked.get(id);
    return `${label}: ${item ? fmtWI(item) : `#${id}`}`;
  };
  const relLines = [
    ...parents.map((r) => line("Parent", r)),
    ...children.map((r) => line("Child", r)),
    ...related.map((r) => line("Related", r)),
    ...deps.map((r) => line(r.rel.endsWith("Forward") ? "Successor" : "Predecessor", r)),
  ];

  const prSection = prs.length
    ? `Pull Requests (${prs.length}):\n${prs.map(fmtArtifact).join("\n")}`
    : "";
  const commitSection = commits.length
    ? `Commits (${commits.length}):\n${commits.map(fmtArtifact).join("\n")}`
    : "";
  const buildSection = builds.length
    ? `Builds (${builds.length}):\n${builds.map(fmtArtifact).join("\n")}`
    : "";

  const devLinks = [prSection, commitSection, buildSection].filter(Boolean).join("\n\n");

  // ── Comments (all of them, full text) ─────────────────────────────────────
  const commentBlock =
    comments.length === 0
      ? "No comments."
      : comments
          .map((c) => `[${c.createdDate.slice(0, 16).replace("T", " ")}] ${c.createdBy.displayName} (comment ${c.id})\n${stripHtml(c.text)}`)
          .join("\n\n");

  return [
    core,
    ...Object.entries(RICH_FIELDS).map(([key, title]) => section(title, rich(key))),
    section("Other Fields", extra),
    relLines.length ? section("Linked Work Items", relLines.join("\n")) : "",
    devLinks ? section("Development & Deployment", devLinks) : "",
    section("Comments", commentBlock),
  ]
    .filter(Boolean)
    .join("\n");
}

/** Hard ceiling on page size so a single call can't flood context. */
const MAX_PAGE = 50;
const DEFAULT_PAGE = 15;

/** Clamp a user-supplied page size into [1, MAX_PAGE]. */
function pageSize(top: number | undefined): number {
  if (top == null) return DEFAULT_PAGE;
  return Math.min(MAX_PAGE, Math.max(1, Math.floor(top)));
}

/**
 * Render a page of work items with a "showing X–Y of N" header and a next-page
 * hint, so the model can fetch more deliberately instead of dumping everything.
 */
function fmtPage(
  items: WorkItem[],
  total: number,
  skip: number,
  capped = false,
): string {
  if (total === 0) return "No results.";
  const start = skip + 1;
  const end = skip + items.length;
  const totalLabel = capped ? `${total}+` : `${total}`;
  if (items.length === 0) return `Nothing at skip: ${skip}. There are ${totalLabel} results.`;
  const header = `Showing ${start}-${end} of ${totalLabel}`;
  const body = items.map(fmtWI).join("\n");
  const more =
    end < total
      ? `\n\nMore available. Call again with skip: ${end}`
      : "";
  return `${header}:\n${body}${more}`;
}

/**
 * Wrap a pre-formatted list body with a "showing X–Y" header and a next-page
 * hint for endpoints that page by offset but don't return a total (commits,
 * PRs). A full page implies more may exist; a short page is the end.
 */
function fmtOffsetPage(body: string, count: number, skip: number, top: number): string {
  const header = `Showing ${skip + 1}-${skip + count}`;
  const more =
    count >= top ? `\n\nMore may be available. Call again with skip: ${skip + count}` : "";
  return `${header}:\n${body}${more}`;
}

const voteLabel = (vote: number) =>
  vote === 10 ? "approved"
  : vote === 5 ? "approved with suggestions"
  : vote === -5 ? "waiting for author"
  : vote === -10 ? "rejected"
  : "no vote";

const indent = (text: string, n: number) => text.replace(/^/gm, " ".repeat(n));

const str = (a: Record<string, unknown>, k: string) => a[k] as string;
const num = (a: Record<string, unknown>, k: string) => a[k] as number;
const opt = <T>(a: Record<string, unknown>, k: string): T | undefined =>
  a[k] != null ? (a[k] as T) : undefined;

// ═════════════════════════════════════════════════════════════════════════════
// Tools
// ═════════════════════════════════════════════════════════════════════════════

const PR_VOTES: Record<string, number> = {
  approve: 10,
  approve_with_suggestions: 5,
  reset: 0,
  wait_for_author: -5,
  reject: -10,
};
// "target is the source's ..."
const LINKS: Record<string, string> = {
  parent: "System.LinkTypes.Hierarchy-Reverse",
  child: "System.LinkTypes.Hierarchy-Forward",
  related: "System.LinkTypes.Related",
  successor: "System.LinkTypes.Dependency-Forward",
  predecessor: "System.LinkTypes.Dependency-Reverse",
};

const S = { type: "string" } as const;
const N = { type: "number" } as const;
const B = { type: "boolean" } as const;
const text = (description: string) => ({ type: "string", description }) as const;
const number = (description: string) => ({ type: "number", description }) as const;
const flag = (description: string) => ({ type: "boolean", description }) as const;
const oneOf = (values: string[], description?: string) => ({ type: "string", enum: values, ...(description ? { description } : {}) });
const list = (type: "string" | "number", description?: string) => ({ type: "array", items: { type }, ...(description ? { description } : {}) });

const page = { top: number("Page size, default 15, max 50"), skip: number("Results to skip") };
const repo = text("Repo name. Optional if the project has one");
const ref = text("Branch or full commit SHA. Default branch if omitted");
const team = text("Default: the project's default team");
const pr = number("Pull request ID");

const workItemFields = {
  title: S,
  description: text("Markdown or HTML"),
  acceptanceCriteria: text("Markdown or HTML"),
  reproSteps: text("Bugs. Markdown or HTML"),
  state: S,
  assignedTo: text('Email, display name, or "me". Empty to unassign'),
  priority: number("1 (highest) to 4"),
  storyPoints: N,
  originalEstimate: number("Hours"),
  remainingWork: number("Hours"),
  iterationPath: text("Sprint, exactly as list_paths shows it"),
  areaPath: text("Exactly as list_paths shows it"),
  tags: text("Semicolon-separated. Replaces existing tags"),
  fields: { type: "object", description: 'Any other field by reference name, e.g. {"Custom.Team": "Core"}' },
};

function tool(name: string, description: string, properties: Record<string, object>, required: string[] = []): Tool {
  return { name, description, inputSchema: { type: "object", properties, ...(required.length ? { required } : {}) } };
}

export const TOOLS: Tool[] = [
  tool("auth_status", "Who is signed in, the active project, and what the account can reach in Azure DevOps and Teams.", {}),
  tool("switch_project", "Change the active Azure DevOps project. Without a name, list them all.", { project: S }),

  // ── Work items ─────────────────────────────────────────────────────────────
  tool("list_work_items", "Find work items, newest change first. All filters combine.", {
    mine: flag("Assigned to me and not finished"),
    assignedTo: text('Email, display name, or "me". Empty for unassigned'),
    open: flag("Leave out Closed, Done, Completed and Removed"),
    sprint: flag("Current sprint only"),
    state: S,
    type: text("Bug, Task, User Story, ..."),
    keyword: text("Text in title or description"),
    parentId: number("Children of this work item"),
    ...page,
  }),
  tool("query_wiql", "Find work items with a raw WIQL query, for what list_work_items can't express.", { wiql: S, ...page }, ["wiql"]),
  tool("get_work_item", "Everything on one work item: all fields, comments with IDs, parent, children, links, PRs.", {
    id: N,
    history: flag("Add who changed what, and when"),
    images: flag("Add inline images. Slow"),
  }, ["id"]),
  tool("create_work_item", "Create a work item.", {
    type: text("Task, Bug, User Story, Feature, Epic, ..."), ...workItemFields, parentId: N,
  }, ["type", "title"]),
  tool("update_work_item", "Change a work item. Pass only what changes.", {
    id: N, ...workItemFields, parentId: number("New parent. 0 removes it"), comment: text("Add a comment too. Markdown or HTML"),
  }, ["id"]),
  tool("add_comment", "Comment on a work item, or edit a comment by passing commentId.", {
    id: number("Work item ID"), text: text("Markdown or HTML"), commentId: number("Edit this comment instead"),
  }, ["id", "text"]),
  tool("delete_comment", "Delete a work item comment.", { id: number("Work item ID"), commentId: N }, ["id", "commentId"]),
  tool("delete_work_item", "Move a work item to the Recycle Bin.", { id: N, destroy: flag("Delete for good. Can't be undone") }, ["id"]),
  tool("link_work_items", "Link two work items. The target becomes the source's parent, child, etc.", {
    sourceId: N, targetId: N, linkType: oneOf(Object.keys(LINKS)), comment: S,
  }, ["sourceId", "targetId", "linkType"]),

  // ── Planning ───────────────────────────────────────────────────────────────
  tool("get_sprint", "Current sprint dates and team capacity, or every sprint with all: true.", { team, all: B }),
  tool("get_backlog", "Product backlog in priority order.", { team, level: text("e.g. Microsoft.EpicCategory. Default: stories"), ...page }),
  tool("get_board", "Kanban columns, WIP limits, and the states they map to.", { team, board: text("Default: the first") }),
  tool("list_team_members", "People in an Azure DevOps team, with emails.", { team }),
  tool("list_paths", "Sprint (iteration) and area paths, in the form create and update take.", { kind: oneOf(["iteration", "area"], "Default: both") }),

  // ── Code ───────────────────────────────────────────────────────────────────
  tool("list_repos", "Git repos in the project.", {}),
  tool("list_branches", "Branches, most recently committed first, with commits ahead of and behind the default.", {
    repo, query: text("Only names containing this"), ...page,
  }),
  tool("list_commits", "Recent commits.", { repo, branch: ref, ...page }),
  tool("get_file", "Read a file from a repo, or list a folder.", {
    repo, path: text("Default: the repo root"), branch: ref,
    startLine: number("Default 1"), lines: number("Default 500, max 2000"),
    recursive: flag("Folders: include everything below"),
  }),

  // ── Pull requests ──────────────────────────────────────────────────────────
  tool("list_pull_requests", "Pull requests across the project, or in one repo.", {
    repo: text("Default: every repo"),
    status: oneOf(["active", "completed", "abandoned", "all"], "Default active"),
    createdBy: text('Email, or "me"'),
    reviewer: text('Email, or "me"'),
    targetBranch: S,
    ...page,
  }),
  tool("get_pull_request", "One PR: description, votes, merge status, changed files, linked work items, and comment threads with IDs.", {
    id: pr, resolved: flag("Include resolved threads"),
  }, ["id"]),
  tool("get_pr_diff", "Code changes in a PR as a unified diff.", {
    id: pr, path: text("Only files whose path contains this"),
  }, ["id"]),
  tool("create_pr", "Open a pull request.", {
    repo, title: S, sourceBranch: S, targetBranch: text("Default: the repo's default branch"),
    description: text("Markdown"), isDraft: B,
    reviewers: list("string", "Emails"), workItemIds: list("number"),
    autoComplete: flag("Squash-merge once policies pass"),
  }, ["title", "sourceBranch"]),
  tool("add_pr_comment", "Comment on a PR, reply in a thread, or set a thread's status.", {
    id: pr, text: text("Markdown. Optional when only setting status"),
    threadId: number("Reply in this thread"),
    filePath: text("New comment on this file"), line: number("Line in the new version"),
    status: oneOf(["active", "fixed", "wontFix", "closed", "byDesign", "pending"], "fixed resolves the thread"),
  }, ["id"]),
  tool("vote_pr", "Vote on a PR as me.", { id: pr, vote: oneOf(Object.keys(PR_VOTES)) }, ["id", "vote"]),
  tool("update_pr", "Edit a PR, change reviewers, or complete (merge), auto-complete, abandon or reactivate it.", {
    id: pr, title: S, description: S, isDraft: flag("false publishes a draft"),
    addReviewers: list("string", "Emails"), removeReviewers: list("string", "Emails"), requiredReviewers: flag("Make the added ones required"),
    action: oneOf(["complete", "auto_complete", "cancel_auto_complete", "abandon", "reactivate"], "complete merges now"),
    mergeStrategy: oneOf(["squash", "noFastForward", "rebase", "rebaseMerge"], "Default squash"),
    deleteSourceBranch: flag("On merge. Default true"), mergeMessage: S,
  }, ["id"]),

  // ── Pipelines ──────────────────────────────────────────────────────────────
  tool("list_pipelines", "CI/CD pipelines.", {}),
  tool("list_builds", "Recent builds.", {
    pipeline: text("Name or ID"), branch: S,
    status: oneOf(["all", "inProgress", "completed", "notStarted"]),
    result: oneOf(["succeeded", "failed", "canceled", "partiallySucceeded"]),
    top: number("Default 10, max 50"),
  }),
  tool("get_build", "Why a build failed: its steps, errors, and the logs of failed steps. Without an ID, the latest failed build.", {
    id: number("Build ID"), pipeline: text("Without id: latest failure of this pipeline"),
    step: text("Log of this step instead, by name"),
    logId: number("Log with this ID instead"),
    tail: number("Last lines per log, default 200. 0 for all"),
  }),
  tool("run_pipeline", "Start a pipeline.", {
    pipeline: text("Name or ID"), branch: S, variables: { type: "object", additionalProperties: S },
  }, ["pipeline"]),
  tool("cancel_build", "Stop a running build.", { id: number("Build ID") }, ["id"]),
  tool("list_releases", "Classic releases and where they are deployed.", {
    definitionId: N, status: oneOf(["draft", "active", "abandoned"]), top: number("Default 10, max 50"),
  }),
  tool("create_release", "Create and start a classic release.", { definitionId: N, description: S }, ["definitionId"]),
];

/** Names from 1.x. Not listed, but calls to them still work. */
export const RENAMED: Record<string, (a: Args) => [string, Args]> = {
  list_child_work_items: ({ id, recursive: _, ...a }) => ["list_work_items", { ...a, parentId: id }],
  list_comments: (a) => ["get_work_item", a],
  update_comment: (a) => ["add_comment", a],
  get_work_item_history: ({ top: _, ...a }) => ["get_work_item", { ...a, history: true }],
  list_sprints: (a) => ["get_sprint", { ...a, all: true }],
  list_files: (a) => ["get_file", a],
  list_pr_comments: ({ repo: _, includeResolved, ...a }) => ["get_pull_request", { ...a, resolved: includeResolved ?? true }],
  update_pr_thread: ({ repo: _, ...a }) => ["add_pr_comment", a],
  manage_pr_reviewers: ({ repo: _, add, remove, required, ...a }) =>
    ["update_pr", { ...a, addReviewers: add, removeReviewers: remove, requiredReviewers: required }],
  get_build_logs: (a) => ["get_build", a],
  get_build_timeline: (a) => ["get_build", a],
  // Same tool, but 1.x took the raw relation name
  link_work_items: (a) => ["link_work_items", { ...a, linkType: Object.entries(LINKS).find(([, rel]) => rel === a["linkType"])?.[0] ?? a["linkType"] }],
};

// ═════════════════════════════════════════════════════════════════════════════
// Handler
// ═════════════════════════════════════════════════════════════════════════════

const br = (r: string) => r.replace("refs/heads/", "");
const day = (iso?: string | null) => iso?.slice(0, 10) ?? "?";
const minute = (iso?: string | null) => iso?.slice(0, 16).replace("T", " ") ?? "?";
const skipOf = (a: Args) => Math.max(0, Math.floor(opt<number>(a, "skip") ?? 0));
const html = (a: Args, k: string) => {
  const v = opt<string>(a, k);
  return v === undefined ? undefined : v && markdownToHtml(v);
};

/** "me" → my email, since work item fields want a real identity. */
async function person(client: AzureDevOpsClient, who: string | undefined): Promise<string | undefined> {
  if (who?.toLowerCase() !== "me") return who;
  const me = await client.getMe();
  return me.email ?? me.name;
}

async function workItemInput(client: AzureDevOpsClient, a: Args) {
  return {
    title: opt<string>(a, "title"),
    description: html(a, "description"),
    acceptanceCriteria: html(a, "acceptanceCriteria"),
    reproSteps: html(a, "reproSteps"),
    state: opt<string>(a, "state"),
    assignedTo: await person(client, opt<string>(a, "assignedTo")),
    priority: opt<number>(a, "priority"),
    storyPoints: opt<number>(a, "storyPoints"),
    originalEstimate: opt<number>(a, "originalEstimate"),
    remainingWork: opt<number>(a, "remainingWork"),
    iterationPath: opt<string>(a, "iterationPath"),
    areaPath: opt<string>(a, "areaPath"),
    tags: opt<string>(a, "tags"),
    parentId: opt<number>(a, "parentId"),
    fields: opt<Record<string, unknown>>(a, "fields"),
  };
}

/** Say what the valid names are when a state or type filter can't match anything. */
async function checkStateAndType(client: AzureDevOpsClient, state?: string, type?: string): Promise<string | undefined> {
  if (!state && !type) return undefined;
  const types = await client.listWorkItemTypes().catch(() => []);
  const same = (a: string, b: string) => a.toLowerCase() === b.toLowerCase();
  const chosen = type ? types.filter((t) => same(t.name, type)) : types;
  if (type && types.length && !chosen.length) {
    return `This project has no work item type "${type}". Types: ${types.map((t) => t.name).join(", ")}`;
  }
  const states = [...new Set(chosen.flatMap((t) => t.states ?? []).map((s) => s.name))];
  if (state && states.length && !states.some((s) => same(s, state))) {
    return `${type ? `${type} has` : "This project has"} no state "${state}". States: ${states.join(", ")}`;
  }
  return undefined;
}

async function history(client: AzureDevOpsClient, id: number): Promise<string> {
  const NOISE = new Set([
    "Rev", "AuthorizedDate", "RevisedDate", "ChangedDate", "Watermark", "AuthorizedAs", "PersonId", "ChangedBy",
    "StateChangeDate", "CommentCount", "BoardColumnDone", "ActivatedDate", "ActivatedBy", "ResolvedDate", "ResolvedBy", "ClosedDate", "ClosedBy",
  ]);
  const val = (v: unknown) => {
    if (v == null || v === "") return "(empty)";
    const t = typeof v === "object" && "displayName" in v ? String(v.displayName) : stripHtml(String(v));
    return t.length > 200 ? `${t.slice(0, 200)}...` : t;
  };
  const blocks = (await client.getWorkItemHistory(id)).reverse().flatMap((u) => {
    const changes = Object.entries(u.fields)
      .map(([k, d]) => [k.split(".").pop()!, d] as const)
      .filter(([k]) => !NOISE.has(k))
      .map(([k, d]) => (k === "History" ? `  Comment: ${val(d.newValue)}` : `  ${k}: ${val(d.oldValue)} → ${val(d.newValue)}`));
    // revisedDate is when a revision was replaced (9999 for the latest). ChangedDate is when it happened
    const at = String(u.fields["System.ChangedDate"]?.newValue ?? u.revisedDate);
    return changes.length ? [`[${minute(at)}] ${u.revisedBy?.displayName ?? "?"}\n${changes.join("\n")}`] : [];
  });
  const shown = blocks.slice(0, 50);
  const rest = blocks.length - shown.length;
  return `## History, newest first\n${shown.join("\n") || "No changes."}${rest ? `\n(${rest} older changes left out)` : ""}`;
}

function fmtThread(t: PullRequestThread): string {
  const c = t.threadContext;
  const line = c?.rightFileStart?.line ?? c?.leftFileStart?.line;
  const comments = t.comments
    .filter((x) => x.commentType === "text" && !x.isDeleted)
    .map((x) => `  ${x.author.displayName} · ${minute(x.publishedDate)}\n${indent(x.content ?? "", 4)}`);
  return `Thread ${t.id} [${t.status ?? "no status"}] ${c?.filePath ? `${c.filePath}${line ? `:${line}` : ""}` : "general"}\n${comments.join("\n")}`;
}

const LOCKFILE = /(^|\/)(package-lock\.json|npm-shrinkwrap\.json|yarn\.lock|pnpm-lock\.yaml|bun\.lockb?|poetry\.lock|uv\.lock|Pipfile\.lock|Cargo\.lock|composer\.lock|Gemfile\.lock|go\.sum|packages\.lock\.json)$/i;
const MAX_DIFF = 60_000; // characters, about what one tool result can hold

async function prDiff(client: AzureDevOpsClient, id: number, filter?: string): Promise<string> {
  const repoId = await client.repoOfPullRequest(id);
  const { files, base, head } = await client.listPullRequestChanges(repoId, id);
  const matching = files.filter((f) => !filter || f.item.path.toLowerCase().includes(filter.toLowerCase()));
  // Nobody reviews a lockfile, and one can use up the whole budget
  const lock = filter ? [] : matching.filter((f) => LOCKFILE.test(f.item.path));
  const wanted = matching.filter((f) => !lock.includes(f));
  if (!matching.length) return filter ? `No changed file matches "${filter}". Changed: ${files.map((f) => f.item.path).join(", ")}` : "No changed files.";

  const out: string[] = [];
  const left: string[] = lock.map((f) => `${f.item.path} (lockfile)`);
  let size = 0;
  for (let i = 0; i < wanted.length; i += 8) {
    if (size >= MAX_DIFF) { left.push(...wanted.slice(i).map((f) => f.item.path)); break; }
    const patches = await Promise.all(wanted.slice(i, i + 8).map(async (f) => {
      const path = f.item.path;
      const before = f.originalPath ?? path;
      const added = /\badd\b/.test(f.changeType);
      const deleted = /\bdelete\b/.test(f.changeType);
      let a: string | null, b: string | null;
      try {
        [a, b] = await Promise.all([
          added ? "" : client.getFileContent(repoId, before, base),
          deleted ? "" : client.getFileContent(repoId, path, head),
        ]);
      } catch (e) { // a submodule, for one. The other files are still worth showing
        return { path, patch: `--- ${path}: ${f.changeType}, could not be read: ${e instanceof Error ? e.message : e}` };
      }
      if (a === null || b === null) return { path, patch: `--- ${path}: binary file, ${f.changeType}` };
      if (a === b) return { path, patch: `--- ${path}: ${f.changeType}${f.originalPath ? ` from ${f.originalPath}` : ""}, same content` };
      const patch = createTwoFilesPatch(added ? "/dev/null" : before, deleted ? "/dev/null" : path, a, b, "", "", { context: 3, timeout: 1500 });
      return { path, patch: patch ? patch.replace(/^=+\n/, "").trimEnd() : `--- ${path}: too different to diff. Read it with get_file, branch: ${head}` };
    }));
    for (const { path, patch } of patches) {
      if (out.length && size + patch.length > MAX_DIFF) { left.push(path); continue; }
      const cut = patch.length > MAX_DIFF;
      out.push(cut ? `${patch.slice(0, MAX_DIFF)}\n... (cut. Read the rest with get_file, branch: ${head})` : patch);
      size += patch.length;
    }
  }
  return out.join("\n\n") + (left.length ? `\n\nNot shown. Call again with path for:\n${left.map((p) => `  ${p}`).join("\n")}` : "");
}

type Step = BuildTimeline["records"][number];
const mark = (r: { state?: string; status?: string; result: string | null }) =>
  r.result === "succeeded" ? "✅"
  : r.result === "failed" ? "❌"
  : r.result === "canceled" || r.result === "skipped" ? "⏹"
  : r.result ? "⚠️"
  : (r.state ?? r.status) === "inProgress" ? "🔄"
  : "○";

/** Steps nested the way they ran. Checkpoints and phases carry nothing useful. */
function fmtSteps(records: Step[]): string {
  const shown = new Set(["Stage", "Job", "Task"]);
  const byId = new Map(records.map((r) => [r.id, r]));
  const kids = new Map<string, Step[]>();
  for (const r of records.filter((x) => shown.has(x.type))) {
    let up = r.parentId ? byId.get(r.parentId) : undefined;
    while (up && !shown.has(up.type)) up = up.parentId ? byId.get(up.parentId) : undefined;
    const key = up?.id ?? "";
    kids.set(key, [...(kids.get(key) ?? []), r]);
  }
  const walk = (id: string, depth: number): string[] =>
    (kids.get(id) ?? [])
      .sort((a, b) => (a.startTime ?? "~").localeCompare(b.startTime ?? "~"))
      .flatMap((r) => {
        const secs = r.startTime && r.finishTime ? Math.round((Date.parse(r.finishTime) - Date.parse(r.startTime)) / 1000) : null;
        const info = [secs != null ? `${secs}s` : null, r.warningCount ? `${r.warningCount} warnings` : null, r.log ? `log ${r.log.id}` : null];
        return [`${"  ".repeat(depth)}${mark(r)} ${r.name} (${info.filter(Boolean).join(", ") || r.state})`, ...walk(r.id, depth + 1)];
      });
  return walk("", 0).join("\n");
}

async function getBuild(client: AzureDevOpsClient, a: Args): Promise<CallToolResult> {
  let id = opt<number>(a, "id");
  if (id === undefined) {
    const name = opt<string>(a, "pipeline");
    const [last] = await client.listBuilds({
      pipelineId: name ? await client.resolvePipeline(name) : undefined, result: "failed", top: 1,
    });
    if (!last) return ok("No failed builds.");
    id = last.id;
  }
  const tail = opt<number>(a, "tail") ?? 200;
  // Logs can run to many megabytes, so ask for the end only
  const lengths = tail > 0 ? client.getBuildLogLengths(id).catch(() => new Map<number, number>()) : new Map<number, number>();
  const log = async (logId: number) => {
    const total = (await lengths).get(logId) ?? 0;
    const from = tail > 0 ? Math.max(1, total - tail + 1) : 1;
    // Every line starts with a timestamp nobody reads
    const lines = (await client.getBuildLogContent(id, logId, from)).replace(/^\uFEFF?\d{4}-\d\d-\d\dT[\d:.]+Z ?/gm, "").trimEnd().split(/\r?\n/);
    const all = from - 1 + lines.length;
    return tail > 0 && all > tail ? `(last ${tail} of ${all} lines, tail: 0 for all)\n${lines.slice(-tail).join("\n")}` : lines.join("\n");
  };
  const logId = opt<number>(a, "logId");
  if (logId !== undefined) return ok(await log(logId));

  const [build, timeline] = await Promise.all([client.getBuild(id), client.getBuildTimeline(id)]);
  const records = timeline?.records ?? [];
  const logged = records.filter((r) => r.log);
  const step = opt<string>(a, "step")?.toLowerCase();
  let chosen = step
    ? logged.filter((r) => r.name.toLowerCase().includes(step))
    : logged.filter((r) => r.result === "failed" && r.type === "Task");
  if (step && !chosen.length) throw new Error(`No step matches "${step}". Steps: ${logged.map((r) => r.name).join(", ") || "none yet"}`);
  // A job can fail with no failed task: a timeout, or a lost agent
  if (!step && !chosen.length) chosen = logged.filter((r) => r.result === "failed");

  const errors = records.flatMap((r) => (r.issues ?? []).filter((i) => i.type === "error").map((i) => `  ${r.name}: ${i.message}`));
  const header = [
    `${mark(build)} Build ${build.id} (${build.buildNumber}) ${build.result ?? build.status}`,
    `${build.definition.name} · ${br(build.sourceBranch)} @ ${build.sourceVersion?.slice(0, 8)} · ${build.requestedFor?.displayName} · ${minute(build.startTime ?? build.queueTime)}`,
    build._links.web.href,
    step ? "" : `\n${fmtSteps(records) || "No steps yet."}`,
    errors.length && !step ? `\n## Errors\n${[...new Set(errors)].join("\n")}` : "",
  ].filter(Boolean).join("\n");
  const logs = await Promise.all(chosen.slice(0, 10).map(async (r) => `\n## Log: ${r.name} (log ${r.log!.id})\n${await log(r.log!.id)}`));
  const skipped = chosen.length > 10 ? `\n\n${chosen.length - 10} more matching logs. Pass step or logId.` : "";
  return ok([header, ...logs].join("\n") + skipped);
}

export async function handleTool(client: AzureDevOpsClient, name: string, args: Args): Promise<CallToolResult> {
  try {
    switch (name) {
      // ── Account ────────────────────────────────────────────────────────────
      case "auth_status": {
        const [me, checks] = await Promise.all([client.getMe(), client.project ? client.checkPermissions() : []]);
        const head = [`Signed in as ${me.name}${me.email ? ` <${me.email}>` : ""}`, `Organization: ${client.org}`];
        if (!client.project) return ok([...head, "No project selected. Call switch_project to see them."].join("\n"));
        return ok([...head, `Project: ${client.project}`, ...checks.map((c) => `  ${c.label}: ${c.msg}`)].join("\n"));
      }

      case "switch_project": {
        const projects = await client.listProjects();
        const wanted = opt<string>(args, "project");
        if (!wanted) {
          return ok(`Active: ${client.project ?? "none"}\nProjects in ${client.org}:\n${projects.map((p) => `  ${p.name.trim()}`).join("\n")}`);
        }
        const found = pick("projects", projects, (p) => p.name.trim(), wanted);
        await client.setProject(found.name);
        return ok(`Active project: ${found.name}${client.fromEnv ? " (until restart, since AZURE_PROJECT is set in the MCP config)" : ""}`);
      }

      // ── Work items ─────────────────────────────────────────────────────────
      case "list_work_items": {
        const state = opt<string>(args, "state");
        const type = opt<string>(args, "type");
        const mine = args["mine"] === true;
        const wiql = client.buildListWiql({
          assignedTo: mine ? "me" : opt<string>(args, "assignedTo"),
          openOnly: args["open"] === true || (mine && !state),
          currentSprint: args["sprint"] === true,
          state, type,
          keyword: opt<string>(args, "keyword"),
          parentId: opt<number>(args, "parentId"),
        });
        const skip = skipOf(args);
        const { items, total, capped } = await client.pagedWorkItems(wiql, { skip, top: pageSize(opt<number>(args, "top")) });
        const wrong = total === 0 ? await checkStateAndType(client, state, type) : undefined;
        return wrong ? err(wrong) : ok(fmtPage(items, total, skip, capped));
      }

      case "query_wiql": {
        const skip = skipOf(args);
        const { items, total, capped } = await client.pagedWorkItems(str(args, "wiql"), { skip, top: pageSize(opt<number>(args, "top")) });
        return ok(fmtPage(items, total, skip, capped));
      }

      case "get_work_item": {
        const id = num(args, "id");
        const past = args["history"] === true ? history(client, id) : undefined;
        past?.catch(() => {}); // awaited below, after the item itself has had its say
        const [wi, comments] = await Promise.all([client.getWorkItem(id), client.listComments(id)]);
        const linkedIds = (wi.relations ?? [])
          .filter((r) => r.rel.startsWith("System.LinkTypes."))
          .map((r) => Number(r.url.split("/").pop()));
        const linked = await client.listWorkItemsById([...new Set(linkedIds)], { fields: LIST_FIELDS }).catch(() => []);
        const content: CallToolResult["content"] = [
          { type: "text", text: fmtWIFull(wi, comments, new Map(linked.map((w) => [w.id, w])), client.workItemUrl(wi)) },
        ];
        if (past) content.push({ type: "text", text: await past });
        if (args["images"] === true) {
          const urls = ["System.Description", "Microsoft.VSTS.Common.AcceptanceCriteria", "Microsoft.VSTS.TCM.ReproSteps"]
            .flatMap((f) => extractImageUrls(String(wi.fields[f] ?? "")));
          const images = await Promise.all([...new Set(urls)].slice(0, 8).map((u) => client.downloadAttachment(u)));
          for (const i of images) if (i) content.push({ type: "image", ...i });
          const lost = images.filter((i) => !i).length;
          if (lost) content.push({ type: "text", text: `${lost} image(s) could not be shown: unreachable, too large, or not a PNG, JPEG, GIF or WebP.` });
        }
        return { content };
      }

      case "create_work_item": {
        const wi = await client.createWorkItem({
          ...(await workItemInput(client, args)), type: str(args, "type"), title: str(args, "title"),
        });
        return ok(`Created ${fmtWI(wi)}\n${client.workItemUrl(wi)}`);
      }

      case "update_work_item": {
        const wi = await client.updateWorkItem({
          ...(await workItemInput(client, args)), id: num(args, "id"), comment: html(args, "comment"),
        });
        return ok(`Updated ${fmtWI(wi)}\n${client.workItemUrl(wi)}`);
      }

      case "add_comment": {
        const commentId = opt<number>(args, "commentId");
        const body = markdownToHtml(str(args, "text"));
        const c = commentId !== undefined
          ? await client.updateComment(num(args, "id"), commentId, body)
          : await client.addComment(num(args, "id"), body);
        return ok(`Comment ${c.id} ${commentId !== undefined ? "updated" : "added"} on #${num(args, "id")}.`);
      }

      case "delete_comment":
        await client.deleteComment(num(args, "id"), num(args, "commentId"));
        return ok(`Comment ${num(args, "commentId")} deleted from #${num(args, "id")}.`);

      case "delete_work_item": {
        const destroy = args["destroy"] === true;
        await client.deleteWorkItem(num(args, "id"), destroy);
        return ok(`#${num(args, "id")} ${destroy ? "permanently deleted" : "moved to the Recycle Bin"}.`);
      }

      case "link_work_items": {
        const type = str(args, "linkType");
        await client.linkWorkItems(num(args, "sourceId"), num(args, "targetId"), LINKS[type]!, opt<string>(args, "comment"));
        return ok(`#${num(args, "targetId")} is now ${type === "related" ? "related to" : `the ${type} of`} #${num(args, "sourceId")}.`);
      }

      // ── Planning ───────────────────────────────────────────────────────────
      case "get_sprint": {
        const team = await client.resolveTeam(opt<string>(args, "team"));
        const dates = (i: { attributes: { startDate?: string; finishDate?: string } }) =>
          i.attributes.startDate ? `${day(i.attributes.startDate)} to ${day(i.attributes.finishDate)}` : "no dates";
        const now = await client.getCurrentIteration(team);
        if (args["all"] === true) {
          const all = await client.listIterations(team);
          return ok(`Sprints of ${team}:\n${all.map((i) => `  ${i.name} (${dates(i)})${i.id === now?.id ? " current" : ""}  ${i.path}`).join("\n") || "  none"}`);
        }
        if (!now) return ok(`${team} has no current sprint. Pass all: true to see every sprint.`);
        const end = now.attributes.finishDate;
        const ended = end !== undefined && Date.parse(end) + 86_400_000 < Date.now();
        const capacity = await client.listTeamCapacities(team, now.id).catch(() => []);
        return ok([
          `${now.name} · ${team}`,
          `${dates(now)}${ended ? ". It has ended, and Azure DevOps still treats it as current because no later sprint has dates" : ""}`,
          `iterationPath: ${now.path}`,
          ...capacity.map((c) => {
            const hours = c.activities.reduce((n, x) => n + x.capacityPerDay, 0);
            const off = c.daysOff?.length ? `, off ${c.daysOff.map((d) => `${day(d.start)} to ${day(d.end)}`).join(", ")}` : "";
            return `  ${c.teamMember.displayName}: ${hours}h/day${off}`;
          }),
        ].join("\n"));
      }

      case "get_backlog": {
        const team = await client.resolveTeam(opt<string>(args, "team"));
        const top = pageSize(opt<number>(args, "top"));
        const skip = skipOf(args);
        const { items, total } = await client.getBacklog(team, opt<string>(args, "level"), skip, top);
        return ok(`Backlog of ${team}, highest priority first. ${fmtPage(items, total, skip)}`);
      }

      case "get_board": {
        const team = await client.resolveTeam(opt<string>(args, "team"));
        const boards = await client.listBoards(team);
        if (!boards.length) return ok(`${team} has no boards.`);
        const wanted = opt<string>(args, "board");
        const board = await client.getBoard(team, (wanted ? pick("boards", boards, (b) => b.name, wanted) : boards[0]!).id);
        const others = boards.filter((b) => b.name !== board.name).map((b) => b.name);
        return ok([
          `Board ${board.name} · ${team}${others.length ? ` (others: ${others.join(", ")})` : ""}`,
          ...board.columns.map((c) => {
            const states = Object.entries(c.stateMappings).map(([t, s]) => `${t}: ${s}`).join(", ");
            return `  ${c.name}${c.itemLimit > 0 ? ` (WIP limit ${c.itemLimit})` : ""}  ${states}`;
          }),
        ].join("\n"));
      }

      case "list_team_members": {
        const team = await client.resolveTeam(opt<string>(args, "team"));
        const members = await client.getTeamMembers(team);
        return ok(`${team}:\n${members.map((m) => `  ${m.identity.displayName} <${m.identity.uniqueName}>${m.isTeamAdmin ? " admin" : ""}`).join("\n")}`);
      }

      case "list_paths": {
        const kind = opt<string>(args, "kind");
        const [sprints, areas] = await Promise.all([
          kind === "area" ? [] : client.listIterationPaths(),
          kind === "iteration" ? [] : client.listAreaPaths(),
        ]);
        return ok([
          ...(kind === "area" ? [] : ["iterationPath:", ...sprints.map((p) => `  ${p.path}${p.startDate ? ` (${day(p.startDate)} to ${day(p.finishDate)})` : ""}`)]),
          ...(kind === "iteration" ? [] : ["areaPath:", ...areas.map((p) => `  ${p.path}`)]),
        ].join("\n"));
      }

      // ── Code ───────────────────────────────────────────────────────────────
      case "list_repos": {
        const repos = await client.listRepositories();
        return ok(repos.map((r) =>
          `${r.name}${r.isDisabled ? " (disabled)" : ""}  default: ${r.defaultBranch ? br(r.defaultBranch) : "empty repo"}  ${r.webUrl}`,
        ).join("\n") || "No repos.");
      }

      case "list_branches": {
        const r = await client.resolveRepo(opt<string>(args, "repo"));
        const q = opt<string>(args, "query")?.toLowerCase() ?? "";
        const all = (await client.listBranches(r.id)).filter((b) => b.name.toLowerCase().includes(q));
        const skip = skipOf(args);
        const shown = all.slice(skip, skip + pageSize(opt<number>(args, "top")));
        if (!shown.length) return ok(all.length ? `Nothing at skip: ${skip}. There are ${all.length} branches.` : "No branches match.");
        const end = skip + shown.length;
        return ok([
          `Showing ${skip + 1}-${end} of ${all.length}:`,
          ...shown.map((b) => `${b.name}${b.isBaseVersion ? " (default)" : `  ${b.aheadCount} ahead, ${b.behindCount} behind`}  ${day(b.commit?.committer?.date)} ${b.commit?.committer?.name ?? ""}`.trimEnd()),
          end < all.length ? `\nMore available. Call again with skip: ${end}` : "",
        ].join("\n").trimEnd());
      }

      case "list_commits": {
        const r = await client.resolveRepo(opt<string>(args, "repo"));
        const top = pageSize(opt<number>(args, "top"));
        const skip = skipOf(args);
        const commits = await client.listCommits(r.id, opt<string>(args, "branch"), top, skip);
        if (!commits.length) return ok("No commits.");
        const body = commits.map((c) => `${c.commitId.slice(0, 8)} ${day(c.author.date)} ${c.author.name}: ${c.comment.split("\n")[0]}`).join("\n");
        return ok(fmtOffsetPage(body, commits.length, skip, top));
      }

      case "get_file": {
        const r = await client.resolveRepo(opt<string>(args, "repo"));
        const path = `/${(opt<string>(args, "path") ?? "").replace(/^\/+|\/+$/g, "")}`;
        const at = opt<string>(args, "branch");
        const recursive = args["recursive"] === true;
        // Most calls want a file. Azure DevOps refuses a folder here, and only then is it listed
        const content = path === "/" || recursive ? undefined : await client.getFileContent(r.id, path, at)
          .catch((e) => { if (e instanceof ApiError && ![401, 403, 404, 429].includes(e.status)) return undefined; throw e; });
        if (content === undefined) {
          const inside = (await client.listFiles(r.id, path, at, recursive)).filter((e) => e.path !== path);
          const shown = inside.slice(0, 500).map((e) => `${e.path}${e.isFolder ? "/" : ""}`);
          return ok(`${r.name}:${path}\n${shown.join("\n") || "(empty)"}${inside.length > 500 ? `\n${inside.length - 500} more. Pass a deeper path.` : ""}`);
        }
        if (content === null) return ok(`${path} is a binary file.`);
        const all = content.split(/\r?\n/);
        const start = Math.max(1, Math.floor(opt<number>(args, "startLine") ?? 1));
        const count = Math.min(2000, Math.max(1, Math.floor(opt<number>(args, "lines") ?? 500)));
        if (start > all.length) return err(`${path} has ${all.length} lines.`);
        const end = Math.min(all.length, start + count - 1);
        const more = end < all.length ? `\n\n(${all.length - end} more lines. Call again with startLine: ${end + 1})` : "";
        return ok(`${path} lines ${start}-${end} of ${all.length}\n\n${all.slice(start - 1, end).join("\n")}${more}`);
      }

      // ── Pull requests ──────────────────────────────────────────────────────
      case "list_pull_requests": {
        const top = pageSize(opt<number>(args, "top"));
        const skip = skipOf(args);
        const [repoName, by, reviewer] = ["repo", "createdBy", "reviewer"].map((k) => opt<string>(args, k));
        const [repoId, creatorId, reviewerId] = await Promise.all([
          repoName ? client.resolveRepo(repoName).then((r) => r.id) : undefined,
          by ? client.resolvePerson(by) : undefined,
          reviewer ? client.resolvePerson(reviewer) : undefined,
        ]);
        const prs = await client.listPullRequests({
          repoId, creatorId, reviewerId, targetBranch: opt<string>(args, "targetBranch"),
          status: opt<string>(args, "status") ?? "active", top, skip,
        });
        if (!prs.length) return ok("No pull requests match.");
        const body = prs.map((p) => {
          const votes = p.reviewers.filter((r) => r.vote).map((r) => `${r.displayName} ${voteLabel(r.vote)}`);
          return [
            `!${p.pullRequestId} [${p.status}${p.isDraft ? ", draft" : ""}] ${p.title}`,
            `  ${p.repository?.name}: ${br(p.sourceRefName)} → ${br(p.targetRefName)} · ${p.createdBy.displayName} · ${day(p.creationDate)}`,
            [p.mergeStatus === "conflicts" ? "CONFLICTS" : "", votes.join(", ") || "no votes"].filter(Boolean).join(" · ").replace(/^/, "  "),
          ].join("\n");
        }).join("\n");
        return ok(fmtOffsetPage(body, prs.length, skip, top));
      }

      case "get_pull_request": {
        const id = num(args, "id");
        const p = await client.getPullRequest(id);
        const repoId = p.repository!.id;
        const [changes, threads, workItems] = await Promise.all([
          client.listPullRequestChanges(repoId, id),
          client.listPullRequestThreads(repoId, id),
          client.listPullRequestWorkItems(repoId, id),
        ]);
        const talk = threads.filter((t) => !t.isDeleted && t.comments.some((c) => c.commentType === "text" && !c.isDeleted));
        // A general comment has no status, and nothing marks it as dealt with
        const open = talk.filter((t) => !t.status || t.status === "active" || t.status === "pending");
        const shown = args["resolved"] === true ? talk : open;
        const items = await client.listWorkItemsById(workItems, { fields: LIST_FIELDS }).catch(() => []);
        const section = (title: string, lines: string[]) => `\n## ${title}\n${lines.join("\n") || "None"}`;
        return ok([
          `# !${id} ${p.title}`,
          client.pullRequestUrl(p),
          `${p.status}${p.isDraft ? ", draft" : ""} · ${p.repository!.name}: ${br(p.sourceRefName)} → ${br(p.targetRefName)}`,
          `By ${p.createdBy.displayName} on ${day(p.creationDate)}${p.closedDate ? `, closed ${day(p.closedDate)}` : ""}`,
          `Merge: ${p.mergeStatus}${p.autoCompleteSetBy ? `, auto-complete set by ${p.autoCompleteSetBy.displayName}` : ""}`,
          p.labels?.length ? `Labels: ${p.labels.map((l) => l.name).join(", ")}` : "",
          section("Description", [p.description ?? ""].filter(Boolean)),
          section("Reviewers", p.reviewers.map((r) => `${r.displayName}${r.isRequired ? " (required)" : ""}: ${voteLabel(r.vote)}`)),
          section("Work items", items.map(fmtWI)),
          section(`Changed files (${changes.files.length}), read them with get_pr_diff`,
            changes.files.map((c) => `${c.changeType} ${c.item.path}${c.originalPath ? ` (from ${c.originalPath})` : ""}`)),
          section(`Comments (${open.length} open, ${talk.length - open.length} resolved${shown === open && talk.length > open.length ? ", hidden" : ""})`, shown.map(fmtThread)),
        ].filter(Boolean).join("\n"));
      }

      case "get_pr_diff":
        return ok(await prDiff(client, num(args, "id"), opt<string>(args, "path")));

      case "create_pr": {
        const r = await client.resolveRepo(opt<string>(args, "repo"));
        let p = await client.createPullRequest({
          repoId: r.id,
          title: str(args, "title"),
          sourceBranch: str(args, "sourceBranch"),
          targetBranch: opt<string>(args, "targetBranch") ?? r.defaultBranch ?? "main",
          description: opt<string>(args, "description"),
          isDraft: opt<boolean>(args, "isDraft"),
          reviewers: opt<string[]>(args, "reviewers"),
          workItemIds: opt<number[]>(args, "workItemIds"),
        });
        let note = "";
        if (args["autoComplete"] === true) {
          // The PR exists by now, so a failure here must not look like nothing was created
          try {
            p = await client.updatePullRequest(r.id, p.pullRequestId, {
              autoCompleteSetBy: { id: (await client.getMe()).id },
              completionOptions: { mergeStrategy: "squash", deleteSourceBranch: true },
            });
          } catch (e) { note = `\nAuto-complete was not set: ${e instanceof Error ? e.message : e}`; }
        }
        return ok(`Opened !${p.pullRequestId} ${p.title}\n${br(p.sourceRefName)} → ${br(p.targetRefName)}${p.isDraft ? " (draft)" : ""}${p.autoCompleteSetBy ? ", auto-complete on" : ""}\n${client.pullRequestUrl(p, r)}${note}`);
      }

      case "add_pr_comment": {
        const id = num(args, "id");
        const body = opt<string>(args, "text");
        const status = opt<string>(args, "status");
        const filePath = opt<string>(args, "filePath");
        let threadId = opt<number>(args, "threadId");
        if (!body && !(threadId && status)) return err("Pass text, or threadId with status.");
        if (threadId && filePath) return err("Pass threadId to reply, or filePath for a new comment, not both.");
        const line = opt<number>(args, "line");
        if (line !== undefined && !filePath) return err("line needs filePath.");
        const repoId = await client.repoOfPullRequest(id);
        const done: string[] = [];
        if (body && threadId) {
          await client.replyToPullRequestThread(repoId, id, threadId, body);
          done.push(`Replied in thread ${threadId} on !${id}`);
        } else if (body) {
          threadId = (await client.createPullRequestThread(repoId, id, body, filePath ? { path: filePath, line } : undefined)).id;
          done.push(`Started thread ${threadId} on !${id}${filePath ? ` at ${filePath}${line ? `:${line}` : ""}` : ""}`);
        }
        if (status) {
          try {
            await client.setPullRequestThreadStatus(repoId, id, threadId!, status);
            done.push(`Thread ${threadId} set to ${status}`);
          } catch (e) {
            if (!done.length) throw e;
            done.push(`The status was not changed: ${e instanceof Error ? e.message : e}. The comment is posted, don't send it again`);
          }
        }
        return ok(`${done.join(". ")}.`);
      }

      case "vote_pr": {
        const id = num(args, "id");
        const vote = PR_VOTES[str(args, "vote")]!;
        await client.setPullRequestVote(await client.repoOfPullRequest(id), id, vote);
        return ok(`Your vote on !${id}: ${voteLabel(vote)}.`);
      }

      case "update_pr": {
        const id = num(args, "id");
        const current = await client.getPullRequest(id);
        const repoId = current.repository!.id;
        const add = opt<string[]>(args, "addReviewers") ?? [];
        const remove = opt<string[]>(args, "removeReviewers") ?? [];
        const action = opt<string>(args, "action");
        const body: Args = {};
        for (const k of ["title", "description", "isDraft"]) if (args[k] != null) body[k] = args[k];
        const completionOptions = {
          mergeStrategy: opt<string>(args, "mergeStrategy") ?? "squash",
          deleteSourceBranch: opt<boolean>(args, "deleteSourceBranch") ?? true,
          ...(opt<string>(args, "mergeMessage") ? { mergeCommitMessage: opt<string>(args, "mergeMessage") } : {}),
        };
        switch (action) {
          case "complete":
            Object.assign(body, { status: "completed", lastMergeSourceCommit: current.lastMergeSourceCommit, completionOptions });
            break;
          case "auto_complete":
            Object.assign(body, { autoCompleteSetBy: { id: (await client.getMe()).id }, completionOptions });
            break;
          case "cancel_auto_complete":
            body["autoCompleteSetBy"] = { id: "00000000-0000-0000-0000-000000000000" };
            break;
          case "abandon": body["status"] = "abandoned"; break;
          case "reactivate": body["status"] = "active"; break;
        }
        const changing = Object.keys(body).length > 0;
        if (!changing && !add.length && !remove.length) return err("Nothing to update. Pass a field, reviewers, or an action.");

        // Look everyone up before changing anything, so a typo in one name leaves the PR as it was
        const people = (who: string[]) => Promise.all(who.map(async (name) => ({ name, id: await client.resolvePerson(name) })));
        const [adding, removing] = await Promise.all([people(add), people(remove)]);
        const required = args["requiredReviewers"] === true;
        const lines: string[] = [];
        try {
          for (const { name: who, id: personId } of adding) {
            const now = current.reviewers.find((r) => r.id === personId);
            if (now && (now.isRequired || !required)) { lines.push(`${now.displayName} already is a reviewer`); continue; }
            const r = await client.addPullRequestReviewer(repoId, id, personId, required, now?.vote);
            lines.push(`Added ${required ? "required " : ""}reviewer ${r.displayName ?? who}`);
          }
          for (const { name: who, id: personId } of removing) {
            await client.removePullRequestReviewer(repoId, id, personId);
            lines.push(`Removed reviewer ${who}`);
          }
          if (changing) {
            const p = await client.updatePullRequest(repoId, id, body);
            // Azure DevOps merges in the background and can still refuse
            const pending = action === "complete" && p.status !== "completed" ? ". The merge is still running, check with get_pull_request" : "";
            lines.push(`${p.status}${p.isDraft ? ", draft" : ""}, merge ${p.mergeStatus}${p.autoCompleteSetBy ? `, auto-complete set by ${p.autoCompleteSetBy.displayName}` : ""}${pending}`);
          }
        } catch (e) {
          if (!lines.length) throw e;
          return err(`!${id} was only partly updated.\n${lines.join("\n")}\nThen it failed: ${e instanceof Error ? e.message : e}`);
        }
        return ok(`!${id} ${body["title"] ?? current.title}\n${lines.join("\n")}`);
      }

      // ── Pipelines ──────────────────────────────────────────────────────────
      case "list_pipelines": {
        const pipelines = await client.listPipelines();
        return ok(pipelines.map((p) => `${p.id}  ${p.name}${p.folder && p.folder !== "\\" ? `  (${p.folder})` : ""}`).join("\n") || "No pipelines.");
      }

      case "list_builds": {
        const which = opt<string>(args, "pipeline");
        const builds = await client.listBuilds({
          pipelineId: which ? await client.resolvePipeline(which) : undefined,
          branch: opt<string>(args, "branch"),
          status: opt(args, "status"),
          result: opt(args, "result"),
          top: pageSize(opt<number>(args, "top") ?? 10),
        });
        return ok(builds.map((b) => {
          const secs = b.startTime && b.finishTime ? Math.round((Date.parse(b.finishTime) - Date.parse(b.startTime)) / 1000) : null;
          const took = secs == null ? b.status : secs < 90 ? `${secs}s` : `${Math.round(secs / 60)}m`;
          return `${mark(b)} ${b.id}  ${b.definition.name} · ${br(b.sourceBranch)} · ${b.result ?? b.status} · ${took} · ${b.requestedFor?.displayName} · ${minute(b.startTime ?? b.queueTime)}`;
        }).join("\n") || "No builds match.");
      }

      case "get_build":
        return await getBuild(client, args);

      case "run_pipeline": {
        const b = await client.queueBuild(
          await client.resolvePipeline(str(args, "pipeline")),
          opt<string>(args, "branch"),
          opt<Record<string, string>>(args, "variables"),
        );
        return ok(`Started build ${b.id} of ${b.definition.name} on ${br(b.sourceBranch)}\n${b._links.web.href}`);
      }

      case "cancel_build":
        await client.cancelBuild(num(args, "id"));
        return ok(`Asked build ${num(args, "id")} to stop.`);

      case "list_releases": {
        const releases = await client.listReleases({
          definitionId: opt<number>(args, "definitionId"),
          status: opt(args, "status"),
          top: pageSize(opt<number>(args, "top") ?? 10),
        });
        return ok(releases.map((r) =>
          `${r.id} ${r.name} [${r.status}] ${r.releaseDefinition.name} · ${r.createdBy.displayName} · ${day(r.createdOn)}\n  ${r.environments.map((e) => `${e.name}: ${e.status}`).join(", ") || "no environments"}`,
        ).join("\n") || "No releases.");
      }

      case "create_release": {
        const r = await client.createRelease(num(args, "definitionId"), opt<string>(args, "description"));
        return ok(`Created release ${r.id} ${r.name} from ${r.releaseDefinition.name}\n${r._links.web.href}`);
      }

      default:
        return err(`Unknown tool: ${name}`);
    }
  } catch (e) {
    return fail(e);
  }
}
