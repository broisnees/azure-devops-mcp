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

      // ── Pull requests ─────────────────────────────────────────────────────────
      case "list_pull_requests": {
        const top = pageSize(opt<number>(args, "top") ?? 20);
        const skip = Math.max(0, opt<number>(args, "skip") ?? 0);
        const prs = await client.listPullRequests(
          str(args, "repo"),
          (opt(args, "status") ?? "active") as "active" | "completed" | "abandoned" | "all",
          top,
          skip,
        );
        if (prs.length === 0) return ok(skip > 0 ? "No more pull requests." : "No pull requests found.");
        const body = prs
          .map((pr) =>
            [
              `#${pr.pullRequestId} [${pr.status}${pr.isDraft ? "/draft" : ""}] ${pr.title}`,
              `  By:     ${pr.createdBy.displayName}`,
              `  Branch: ${pr.sourceRefName.replace("refs/heads/", "")} → ${pr.targetRefName.replace("refs/heads/", "")}`,
              `  Merge:  ${pr.mergeStatus}`,
              pr.reviewers.length
                ? `  Votes:  ${pr.reviewers.map((r) => `${r.displayName}:${voteLabel(r.vote)}`).join(", ")}`
                : "",
            ]
              .filter(Boolean)
              .join("\n"),
          )
          .join("\n\n");
        return ok(fmtOffsetPage(body, prs.length, skip, top));
      }

      case "create_pr": {
        const repo = str(args, "repo");
        const targetBranch =
          opt<string>(args, "targetBranch") ??
          (await client.getRepository(repo)).defaultBranch ??
          "main";
        let pr = await client.createPullRequest({
          repoId: repo,
          title: str(args, "title"),
          sourceBranch: str(args, "sourceBranch"),
          targetBranch,
          description: opt<string>(args, "description"),
          isDraft: opt<boolean>(args, "isDraft"),
          reviewers: opt<string[]>(args, "reviewers"),
          workItemIds: opt<number[]>(args, "workItemIds"),
        });
        if (opt<boolean>(args, "autoComplete")) {
          pr = await client.updatePullRequest(repo, pr.pullRequestId, {
            autoCompleteSetBy: { id: await client.getMyIdentityId() },
            completionOptions: { mergeStrategy: "squash", deleteSourceBranch: true },
          });
        }
        return ok(
          [
            `Pull request created:`,
            `  #${pr.pullRequestId}  ${pr.title}`,
            `  ${pr.sourceRefName.replace("refs/heads/", "")} → ${pr.targetRefName.replace("refs/heads/", "")}`,
            `  Status: ${pr.status}${pr.isDraft ? " (draft)" : ""}`,
            pr.reviewers.length ? `  Reviewers: ${pr.reviewers.map((r) => r.displayName).join(", ")}` : "",
            pr.autoCompleteSetBy ? `  Auto-complete: on` : "",
          ]
            .filter(Boolean)
            .join("\n"),
        );
      }

      case "get_pull_request": {
        const repo = str(args, "repo");
        const id = num(args, "id");
        const [pr, changes, threads, wiIds] = await Promise.all([
          client.getPullRequest(repo, id),
          client.listPullRequestChanges(repo, id).catch(() => []),
          client.listPullRequestThreads(repo, id).catch(() => []),
          client.listPullRequestWorkItems(repo, id).catch(() => []),
        ]);
        const br = (r: string) => r.replace("refs/heads/", "");
        const reviewers = pr.reviewers.map(
          (r) => `  • ${r.displayName}${r.isRequired ? " (required)" : ""}: ${voteLabel(r.vote)}`,
        );
        const userThreads = threads.filter(
          (t) => !t.isDeleted && t.comments.some((c) => c.commentType === "text"),
        );
        const open = userThreads.filter((t) => t.status === "active" || t.status === "pending");
        const files = changes
          .filter((c) => !c.item.isFolder)
          .map((c) => `  ${c.changeType.padEnd(8)} ${c.item.path}${c.originalPath ? `  (from ${c.originalPath})` : ""}`);
        return ok(
          [
            `# PR #${pr.pullRequestId}: ${pr.title}`,
            ``,
            `Status:  ${pr.status}${pr.isDraft ? " (draft)" : ""}`,
            `Branch:  ${br(pr.sourceRefName)} → ${br(pr.targetRefName)}`,
            `Merge:   ${pr.mergeStatus}`,
            `By:      ${pr.createdBy.displayName} · ${pr.creationDate.slice(0, 10)}`,
            pr.closedDate ? `Closed:  ${pr.closedDate.slice(0, 10)}` : "",
            pr.autoCompleteSetBy ? `Auto-complete: set by ${pr.autoCompleteSetBy.displayName}` : "",
            pr.labels?.length ? `Labels:  ${pr.labels.map((l) => l.name).join(", ")}` : "",
            pr.repository?.webUrl ? `URL:     ${pr.repository.webUrl}/pullrequest/${pr.pullRequestId}` : "",
            pr.description ? `\n## Description\n${pr.description}` : "",
            `\n## Reviewers\n${reviewers.length ? reviewers.join("\n") : "  none"}`,
            wiIds.length ? `\n## Linked Work Items\n  ${wiIds.map((w) => `#${w}`).join(", ")}` : "",
            `\n## Comments\n  ${userThreads.length} thread(s), ${open.length} open. Use list_pr_comments to read them.`,
            `\n## Changed Files (${files.length})\n${files.join("\n") || "  none"}`,
          ]
            .filter(Boolean)
            .join("\n"),
        );
      }

      case "list_pr_comments": {
        const includeResolved = opt<boolean>(args, "includeResolved") ?? true;
        const threads = (await client.listPullRequestThreads(str(args, "repo"), num(args, "id")))
          .filter((t) => !t.isDeleted && t.comments.some((c) => c.commentType === "text"))
          .filter((t) => includeResolved || t.status === "active" || t.status === "pending");
        if (threads.length === 0) return ok("No comment threads.");
        return ok(
          threads
            .map((t) => {
              const ctx = t.threadContext;
              const line = ctx?.rightFileStart?.line ?? ctx?.leftFileStart?.line;
              const where = ctx ? `${ctx.filePath}${line ? `:${line}` : ""}` : "general";
              const comments = t.comments
                .filter((c) => c.commentType === "text" && !c.isDeleted)
                .map((c) => `  ${c.parentCommentId ? "↳ " : ""}${c.author.displayName} · ${c.publishedDate.slice(0, 16).replace("T", " ")}\n${indent(c.content ?? "", c.parentCommentId ? 6 : 4)}`);
              return `Thread #${t.id} [${t.status ?? "—"}] ${where}\n${comments.join("\n")}`;
            })
            .join("\n\n"),
        );
      }

      case "add_pr_comment": {
        const repo = str(args, "repo");
        const id = num(args, "id");
        const threadId = opt<number>(args, "threadId");
        if (threadId != null) {
          const c = await client.replyToPullRequestThread(repo, id, threadId, str(args, "text"));
          return ok(`Replied in thread #${threadId} (comment ${c.id}).`);
        }
        const filePath = opt<string>(args, "filePath");
        const t = await client.createPullRequestThread(
          repo,
          id,
          str(args, "text"),
          filePath ? { path: filePath, line: opt<number>(args, "line") } : undefined,
        );
        return ok(`Thread #${t.id} created on PR #${id}${filePath ? ` at ${filePath}${opt<number>(args, "line") ? `:${opt<number>(args, "line")}` : ""}` : ""}.`);
      }

      case "update_pr_thread": {
        await client.setPullRequestThreadStatus(
          str(args, "repo"),
          num(args, "id"),
          num(args, "threadId"),
          str(args, "status"),
        );
        return ok(`Thread #${num(args, "threadId")} set to ${str(args, "status")}.`);
      }

      case "vote_pr": {
        const vote = PR_VOTES[str(args, "vote")];
        if (vote == null) return fail(`Unknown vote "${str(args, "vote")}". Use one of: ${Object.keys(PR_VOTES).join(", ")}`);
        await client.setPullRequestVote(str(args, "repo"), num(args, "id"), vote);
        return ok(`Voted ${voteLabel(vote)} on PR #${num(args, "id")}.`);
      }

      case "manage_pr_reviewers": {
        const repo = str(args, "repo");
        const id = num(args, "id");
        const add = opt<string[]>(args, "add") ?? [];
        const remove = opt<string[]>(args, "remove") ?? [];
        if (!add.length && !remove.length) return fail("Pass reviewers to add and/or remove.");
        const required = opt<boolean>(args, "required") ?? false;
        const added = await Promise.all(add.map((r) => client.addPullRequestReviewer(repo, id, r, required)));
        await Promise.all(remove.map((r) => client.removePullRequestReviewer(repo, id, r)));
        return ok(
          [
            added.length ? `Added${required ? " (required)" : ""}: ${added.map((r) => r.displayName).join(", ")}` : "",
            remove.length ? `Removed: ${remove.join(", ")}` : "",
          ]
            .filter(Boolean)
            .join("\n"),
        );
      }

      case "update_pr": {
        const repo = str(args, "repo");
        const id = num(args, "id");
        const action = opt<string>(args, "action");
        const body: Record<string, unknown> = {};
        for (const k of ["title", "description", "isDraft"]) if (args[k] != null) body[k] = args[k];
        const completionOptions = {
          mergeStrategy: opt<string>(args, "mergeStrategy") ?? "squash",
          deleteSourceBranch: opt<boolean>(args, "deleteSourceBranch") ?? true,
          ...(opt<string>(args, "mergeMessage") ? { mergeCommitMessage: opt<string>(args, "mergeMessage") } : {}),
        };
        if (action === "complete") {
          const cur = await client.getPullRequest(repo, id);
          body["status"] = "completed";
          body["lastMergeSourceCommit"] = cur.lastMergeSourceCommit;
          body["completionOptions"] = completionOptions;
        } else if (action === "abandon") {
          body["status"] = "abandoned";
        } else if (action === "reactivate") {
          body["status"] = "active";
        } else if (action === "auto_complete") {
          body["autoCompleteSetBy"] = { id: await client.getMyIdentityId() };
          body["completionOptions"] = completionOptions;
        } else if (action === "cancel_auto_complete") {
          body["autoCompleteSetBy"] = { id: "00000000-0000-0000-0000-000000000000" };
        }
        if (Object.keys(body).length === 0) return fail("Nothing to update. Pass a field to change or an action.");
        const pr = await client.updatePullRequest(repo, id, body);
        return ok(
          [
            `PR #${pr.pullRequestId}: ${pr.title}`,
            `  Status: ${pr.status}${pr.isDraft ? " (draft)" : ""}`,
            `  Merge:  ${pr.mergeStatus}`,
            pr.autoCompleteSetBy ? `  Auto-complete: set by ${pr.autoCompleteSetBy.displayName}` : "",
          ]
            .filter(Boolean)
            .join("\n"),
        );
      }

      case "list_branches": {
        const branches = await client.listBranches(str(args, "repo"));
        if (branches.length === 0) return ok("No branches.");
        return ok(
          branches
            .map((b) =>
              b.isBaseVersion
                ? `${b.name}  (default)`
                : `${b.name}  ↑${b.aheadCount} ↓${b.behindCount}`,
            )
            .join("\n"),
        );
      }

      // ── Repositories ────────────────────────────────────────────────────────
      case "list_repos": {
        const repos = await client.listRepositories();
        if (repos.length === 0) return ok("No repositories found.");
        return ok(
          `${repos.length} repositor${repos.length === 1 ? "y" : "ies"}:\n\n` +
          repos.map((r) => [
            `${r.name}`,
            `  ID:      ${r.id}`,
            `  Branch:  ${r.defaultBranch?.replace("refs/heads/", "") ?? "—"}`,
            `  Size:    ${r.size ? `${Math.round(r.size / 1024)} KB` : "—"}`,
            `  URL:     ${r.remoteUrl}`,
          ].join("\n")).join("\n\n"),
        );
      }

      case "list_commits": {
        const top = pageSize(opt<number>(args, "top") ?? 20);
        const skip = Math.max(0, opt<number>(args, "skip") ?? 0);
        const commits = await client.listCommits(
          str(args, "repo"),
          opt<string>(args, "branch"),
          top,
          skip,
        );
        if (commits.length === 0) return ok(skip > 0 ? "No more commits." : "No commits found.");
        const body = commits.map((c) =>
          `${c.commitId.slice(0, 8)}  ${c.author.date.slice(0, 10)}  ${c.author.name}\n  ${c.comment.split("\n")[0]}`
        ).join("\n");
        return ok(fmtOffsetPage(body, commits.length, skip, top));
      }

      case "get_file": {
        const result = await client.getFileContent(
          str(args, "repo"),
          str(args, "path"),
          opt<string>(args, "branch"),
        );
        if (result.isBinary) return ok(`[Binary file: ${result.path}]`);
        const lines = result.content.split("\n");
        const header = `// ${result.path}${result.commitId ? `  @ ${result.commitId.slice(0, 8)}` : ""}\n\n`;
        // Cap at 500 lines to avoid flooding context
        const body = lines.length > 500
          ? lines.slice(0, 500).join("\n") + `\n\n... (${lines.length - 500} more lines — use a smaller file or specific range)`
          : result.content;
        return ok(header + body);
      }

      case "list_files": {
        const files = await client.listFiles(
          str(args, "repo"),
          opt<string>(args, "path") ?? "/",
          opt<string>(args, "branch"),
        );
        if (files.length === 0) return ok("Empty directory.");
        const dirs = files.filter((f) => f.isFolder);
        const srcs = files.filter((f) => !f.isFolder);
        const fmt = (f: { path: string; isFolder: boolean; size?: number }) => {
          const name = f.path.split("/").pop() ?? f.path;
          return f.isFolder ? `📁 ${name}/` : `   ${name}${f.size ? `  (${Math.round(f.size / 1024) || "<1"} KB)` : ""}`;
        };
        return ok([...dirs, ...srcs].map(fmt).join("\n"));
      }

      // ── Pipelines ────────────────────────────────────────────────────────────
      case "list_pipelines": {
        const pipelines = await client.listPipelines();
        if (pipelines.length === 0) return ok("No pipelines found.");
        return ok(
          `${pipelines.length} pipeline(s):\n\n` +
          pipelines.map((p) =>
            `#${p.id}  ${p.name}${p.folder && p.folder !== "\\" ? `  [${p.folder}]` : ""}`
          ).join("\n"),
        );
      }

      case "run_pipeline": {
        const build = await client.queueBuild(
          num(args, "pipelineId"),
          opt<string>(args, "branch"),
          opt<Record<string, string>>(args, "variables"),
        );
        return ok([
          `Pipeline triggered:`,
          `  Build #${build.id}  ${build.buildNumber}`,
          `  Pipeline: ${build.definition.name}`,
          `  Branch:   ${build.sourceBranch.replace("refs/heads/", "")}`,
          `  Status:   ${build.status}`,
          `  URL:      ${build._links.web.href}`,
        ].join("\n"));
      }

      case "get_build_logs": {
        const buildId = num(args, "buildId");
        const tail = opt<number>(args, "tail");
        const cut = (text: string) => {
          if (tail == null) return text;
          const lines = text.split("\n");
          return lines.length > tail ? `... (${lines.length - tail} lines above)\n${lines.slice(-tail).join("\n")}` : text;
        };
        const logId = opt<number>(args, "logId");
        if (logId != null) return ok(cut(await client.getBuildLogContent(buildId, logId)));

        const records = (await client.getBuildTimeline(buildId)).records ?? [];
        const withLogs = records.filter((r) => r.log?.id != null);
        const step = opt<string>(args, "step")?.toLowerCase();
        const picked: typeof withLogs = step
          ? withLogs.filter((r) => r.name.toLowerCase().includes(step))
          : withLogs.filter((r) => r.result === "failed" && r.type === "Task");
        // A job can fail with no failed task (timeout, agent loss): fall back to any failed record
        if (!step && picked.length === 0) picked.push(...withLogs.filter((r) => r.result === "failed"));
        if (step && picked.length === 0) {
          return fail(`No step matching "${step}". Steps: ${withLogs.map((r) => r.name).join(", ")}`);
        }
        if (picked.length === 0) {
          if (withLogs.length === 0) return ok("No logs available yet.");
          return ok(
            `Build #${buildId}: no failed steps. Step logs (pass logId or step):\n\n` +
              withLogs
                .sort((x, y) => (x.startTime ?? "").localeCompare(y.startTime ?? ""))
                .map((r) => `  log ${r.log!.id}  [${r.type}/${r.result ?? r.state}] ${r.name}`)
                .join("\n"),
          );
        }
        const blocks = await Promise.all(
          picked.map(async (r) => {
            const issues = (r.issues ?? []).map((i) => `  ${i.type}: ${i.message}`).join("\n");
            const text = await client.getBuildLogContent(buildId, r.log!.id);
            return `## ${r.name}  [${r.result ?? r.state}]  log ${r.log!.id}${issues ? `\n${issues}` : ""}\n\n${cut(text)}`;
          }),
        );
        return ok(blocks.join("\n\n"));
      }

      // ── Sprints ──────────────────────────────────────────────────────────────
      case "get_sprint": {
        const teams = await client.listTeams();
        const teamName = opt<string>(args, "team") ?? teams[0]?.name;
        if (!teamName) return ok("No teams found in this project.");
        const [sprint, capacities] = await Promise.all([
          client.getCurrentIteration(teamName),
          client.listTeamCapacities(teamName).catch(() => []),
        ]);
        if (!sprint) return ok(`No active sprint for team "${teamName}".`);
        const lines = [
          `Sprint: ${sprint.name}`,
          `Team:   ${teamName}`,
          `Start:  ${sprint.attributes.startDate?.slice(0, 10) ?? "—"}`,
          `End:    ${sprint.attributes.finishDate?.slice(0, 10) ?? "—"}`,
        ];
        if (capacities.length) {
          lines.push("", "Capacity:");
          for (const c of capacities) {
            const total = c.activities.reduce((s, a) => s + a.capacityPerDay, 0);
            lines.push(`  ${c.teamMember.displayName}  ${total}h/day`);
          }
        }
        return ok(lines.join("\n"));
      }

      case "list_sprints": {
        const teams = await client.listTeams();
        const teamName = opt<string>(args, "team") ?? teams[0]?.name;
        if (!teamName) return ok("No teams found in this project.");
        const iterations = await client.listIterations(teamName);
        if (iterations.length === 0) return ok("No sprints found.");
        return ok(
          `Sprints for "${teamName}" (${iterations.length}):\n\n` +
          iterations.map((it) => {
            const start = it.attributes.startDate?.slice(0, 10) ?? "—";
            const end = it.attributes.finishDate?.slice(0, 10) ?? "—";
            return `${it.name}  (${start} → ${end})`;
          }).join("\n"),
        );
      }

      // ── Backlog ────────────────────────────────────────────────────────────
      case "get_backlog": {
        const teams = await client.listTeams();
        const teamName = opt<string>(args, "team") ?? teams[0]?.name;
        if (!teamName) return ok("No teams found in this project.");
        const top = pageSize(opt<number>(args, "top") ?? 20);
        const skip = Math.max(0, opt<number>(args, "skip") ?? 0);
        const all = await client.getBacklog(teamName, opt<string>(args, "level"));
        if (all.length === 0) return ok("Backlog is empty.");
        const page = all.slice(skip, skip + top);
        const body = page
          .map((b, i) => {
            const rank = skip + i + 1;
            const meta = [
              b.assignedTo !== "Unassigned" ? `@${b.assignedTo}` : null,
              b.storyPoints != null ? `${b.storyPoints}pts` : null,
              b.priority != null ? `P${b.priority}` : null,
            ].filter(Boolean).join(" · ");
            return `${rank}. #${b.id} [${b.type}/${b.state}] ${b.title}${meta ? `  — ${meta}` : ""}`;
          })
          .join("\n");
        const more = skip + page.length < all.length
          ? `\n\n— ${all.length - skip - page.length} more. Call again with skip: ${skip + page.length}.`
          : "";
        return ok(`Backlog for "${teamName}" — ${all.length} item(s):\n\n${body}${more}`);
      }

      // ── Work item history ──────────────────────────────────────────────────
      case "get_work_item_history": {
        const top = opt<number>(args, "top") ?? 15;
        const updates = await client.getWorkItemHistory(num(args, "id"));
        // Most recent first, keep only revisions that actually changed a field.
        const meaningful = updates
          .filter((u) => Object.keys(u.fields).length > 0)
          .reverse()
          .slice(0, top);
        if (meaningful.length === 0) return ok("No change history.");
        const SKIP = new Set([
          "System.Rev", "System.AuthorizedDate", "System.RevisedDate",
          "System.ChangedDate", "System.Watermark", "System.AuthorizedAs",
          "System.PersonId", "System.ChangedBy",
        ]);
        const short = (k: string) => k.split(".").pop() ?? k;
        const val = (v: unknown) => {
          if (v == null || v === "") return "—";
          return typeof v === "object" && v && "displayName" in v
            ? String((v as { displayName: string }).displayName)
            : stripHtml(String(v));
        };
        const blocks = meaningful.map((u) => {
          const who = u.revisedBy?.displayName ?? "—";
          // revisedDate is when this revision was superseded (9999 for the latest); ChangedDate is when it happened
          const changed = u.fields["System.ChangedDate"]?.newValue;
          const when = String(changed ?? u.revisedDate ?? "—").slice(0, 16).replace("T", " ");
          const changes = Object.entries(u.fields)
            .filter(([k]) => !SKIP.has(k))
            .map(([k, d]) => `  ${short(k)}: ${val(d.oldValue)} → ${val(d.newValue)}`);
          return changes.length
            ? `[${when}] ${who}\n${changes.join("\n")}`
            : null;
        }).filter(Boolean);
        return ok(blocks.length ? blocks.join("\n\n") : "No field changes in recent history.");
      }

      // ── Teams & paths ──────────────────────────────────────────────────────
      case "list_team_members": {
        const teams = await client.listTeams();
        const teamName = opt<string>(args, "team") ?? teams[0]?.name;
        if (!teamName) return ok("No teams found in this project.");
        const members = await client.getTeamMembers(teamName);
        if (members.length === 0) return ok(`No members in team "${teamName}".`);
        return ok(
          `Team "${teamName}" — ${members.length} member(s):\n\n` +
          members.map((m) =>
            `${m.identity.displayName}${m.isTeamAdmin ? " (admin)" : ""}  <${m.identity.uniqueName}>`
          ).join("\n"),
        );
      }

      case "list_paths": {
        const kind = str(args, "kind");
        if (kind === "iteration") {
          const paths = await client.listIterationPaths();
          if (paths.length === 0) return ok("No iteration paths found.");
          return ok(
            `Iteration paths (${paths.length}):\n\n` +
            paths.map((p) => {
              const dates = p.startDate || p.finishDate
                ? `  (${p.startDate?.slice(0, 10) ?? "?"} → ${p.finishDate?.slice(0, 10) ?? "?"})`
                : "";
              return `${p.path}${dates}`;
            }).join("\n"),
          );
        }
        const paths = await client.listAreaPaths();
        if (paths.length === 0) return ok("No area paths found.");
        return ok(`Area paths (${paths.length}):\n\n` + paths.map((p) => p.path).join("\n"));
      }

      case "get_board": {
        const teams = await client.listTeams();
        const teamName = opt<string>(args, "team") ?? teams[0]?.name;
        if (!teamName) return ok("No teams found in this project.");
        const boards = await client.listBoards(teamName);
        if (boards.length === 0) return ok(`No boards for team "${teamName}".`);
        const wanted = opt<string>(args, "board");
        const board = wanted
          ? boards.find((b) => b.name.toLowerCase() === wanted.toLowerCase() || b.id === wanted) ?? boards[0]!
          : boards[0]!;
        const detail = await client.getBoard(teamName, board.id);
        return ok(
          `Board "${detail.name}" (team ${teamName}):\n\n` +
          detail.columns.map((c) => {
            const states = Object.entries(c.stateMappings).map(([wit, st]) => `${wit}→${st}`).join(", ");
            const limit = c.itemLimit > 0 ? `  [WIP ${c.itemLimit}]` : "";
            return `│ ${c.name}${limit}${states ? `\n│   ${states}` : ""}`;
          }).join("\n"),
        );
      }

      // ── Build timeline & cancel ──────────────────────────────────────────────
      case "get_build_timeline": {
        const timeline = await client.getBuildTimeline(num(args, "buildId"));
        const records = timeline.records ?? [];
        if (records.length === 0) return ok("No timeline available (build may not have started).");
        const icon = (r: { state: string; result: string | null }) =>
          r.result === "succeeded" ? "✅"
          : r.result === "failed" ? "❌"
          : r.result === "canceled" ? "⏹"
          : r.state === "inProgress" ? "🔄"
          : "○";
        // Sort by type depth (Stage → Phase → Job → Task) then start time.
        const order: Record<string, number> = { Stage: 0, Phase: 1, Job: 2, Task: 3 };
        const sorted = [...records].sort((a, b) =>
          (order[a.type] ?? 9) - (order[b.type] ?? 9) ||
          (a.startTime ?? "").localeCompare(b.startTime ?? ""),
        );
        const lines = sorted.map((r) => {
          const dur = r.startTime && r.finishTime
            ? `${Math.round((new Date(r.finishTime).getTime() - new Date(r.startTime).getTime()) / 1000)}s`
            : "";
          const issues = [
            r.errorCount ? `${r.errorCount} err` : null,
            r.warningCount ? `${r.warningCount} warn` : null,
          ].filter(Boolean).join(", ");
          const indent = "  ".repeat(order[r.type] ?? 0);
          return `${icon(r)} ${indent}${r.name}${dur ? `  (${dur})` : ""}${issues ? `  [${issues}]` : ""}`;
        });
        const failed = sorted.filter((r) => r.result === "failed");
        const header = failed.length
          ? `Build #${num(args, "buildId")} — ${failed.length} failed step(s): ${failed.map((f) => f.name).join(", ")}\n\n`
          : `Build #${num(args, "buildId")} timeline:\n\n`;
        return ok(header + lines.join("\n"));
      }

      case "cancel_build": {
        await client.cancelBuild(num(args, "buildId"));
        return ok(`Build #${num(args, "buildId")} cancellation requested.`);
      }

      // ── Releases ─────────────────────────────────────────────────────────────
      case "list_releases": {
        const releases = await client.listReleases({
          definitionId: opt<number>(args, "definitionId"),
          status: opt<"draft" | "active" | "abandoned">(args, "status"),
          top: opt<number>(args, "top") ?? 10,
        });
        if (releases.length === 0) return ok("No releases found.");
        return ok(
          releases.map((r) => {
            const envs = r.environments.map((e) => {
              const i = e.status === "succeeded" ? "✅"
                : e.status === "failed" || e.status === "rejected" ? "❌"
                : e.status === "inProgress" ? "🔄"
                : e.status === "notStarted" ? "○"
                : "·";
              return `${i} ${e.name}`;
            }).join("  ");
            return [
              `#${r.id} ${r.name} [${r.status}]`,
              `  Def:  ${r.releaseDefinition.name}`,
              `  By:   ${r.createdBy.displayName} · ${r.createdOn.slice(0, 10)}`,
              `  Envs: ${envs || "—"}`,
              `  URL:  ${r._links.web.href}`,
            ].join("\n");
          }).join("\n\n"),
        );
      }

      case "create_release": {
        const r = await client.createRelease(
          num(args, "definitionId"),
          opt<string>(args, "description"),
        );
        return ok([
          `Release created:`,
          `  #${r.id}  ${r.name}`,
          `  Definition: ${r.releaseDefinition.name}`,
          `  Status:     ${r.status}`,
          `  URL:        ${r._links.web.href}`,
        ].join("\n"));
      }

      default:
        return { content: [{ type: "text", text: `Unknown tool: ${name}` }], isError: true };
    }
  } catch (e) {
    return fail(e);
  }
}
