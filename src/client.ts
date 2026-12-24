// ─── Azure DevOps REST API client ────────────────────────────────────────────
// Docs: https://learn.microsoft.com/en-us/rest/api/azure/devops
// API version pinned to 7.1 across all endpoints

import type { AuthSession, StoredAuth } from "./auth.ts";
import { Cache, TTL } from "./cache.ts";
import { MAX_RETRIES, NetworkError, retryDelay, send, sleep } from "./http.ts";
import { ApiError, pick, sniff } from "./tool.ts";

// ═════════════════════════════════════════════════════════════════════════════
// Work Items
// ═════════════════════════════════════════════════════════════════════════════

export interface WorkItem {
  id: number;
  rev: number;
  fields: Record<string, unknown>;
  relations?: Array<{
    rel: string;
    url: string;
    attributes: Record<string, unknown>;
  }>;
  url: string;
}

export interface WorkItemCreate {
  type: string;
  title: string;
  description?: string;
  assignedTo?: string;
  priority?: number;
  tags?: string;
  iterationPath?: string;
  areaPath?: string;
  parentId?: number;
  state?: string;
  storyPoints?: number;
  remainingWork?: number;
  originalEstimate?: number;
  acceptanceCriteria?: string;
  startDate?: string;
  targetDate?: string;
  reproSteps?: string; // Bug-specific
  systemInfo?: string; // Bug-specific
  activity?: string; // Task activity type
  fields?: Record<string, unknown>; // anything else, by reference name
}

export interface WorkItemUpdate {
  id: number;
  title?: string;
  description?: string;
  assignedTo?: string;
  priority?: number;
  tags?: string;
  state?: string;
  iterationPath?: string;
  areaPath?: string;
  storyPoints?: number;
  remainingWork?: number;
  originalEstimate?: number;
  completedWork?: number;
  acceptanceCriteria?: string;
  startDate?: string;
  targetDate?: string;
  parentId?: number; // 0 removes the parent
  reproSteps?: string;
  comment?: string; // Discussion comment / history entry
  fields?: Record<string, unknown>; // anything else, by reference name
}

export interface WorkItemComment {
  id: number;
  workItemId: number;
  text: string;
  createdBy: { displayName: string; uniqueName: string };
  createdDate: string;
  modifiedDate: string;
}

export interface WorkItemType {
  name: string;
  description: string;
  color: string;
  icon: { url: string };
  isDisabled: boolean;
  states?: Array<{ name: string; category: string }>;
}

export interface QueryResult {
  workItems?: Array<{ id: number; url: string }>;
  workItemRelations?: Array<{ target?: { id: number } }>;
  columns: Array<{ referenceName: string; name: string }>;
}

// ═════════════════════════════════════════════════════════════════════════════
// Teams, Iterations, Backlog
// ═════════════════════════════════════════════════════════════════════════════

export interface Team {
  id: string;
  name: string;
  description: string;
  url: string;
}

export interface TeamMember {
  identity: {
    id: string;
    displayName: string;
    uniqueName: string;
    imageUrl: string;
  };
  isTeamAdmin: boolean;
}

export interface TeamCapacity {
  teamMember: {
    id: string;
    displayName: string;
    uniqueName: string;
  };
  activities: Array<{
    name: string;
    capacityPerDay: number;
  }>;
  daysOff: Array<{
    start: string;
    end: string;
  }>;
}

export interface Iteration {
  id: string;
  name: string;
  path: string;
  attributes: {
    startDate?: string;
    finishDate?: string;
    timeFrame?: string; // "current" | "past" | "future"
  };
}

export interface BoardColumn {
  id: string;
  name: string;
  itemLimit: number;
  stateMappings: Record<string, string>;
  isSplit: boolean;
  description: string;
}

// ═════════════════════════════════════════════════════════════════════════════
// Repositories
// ═════════════════════════════════════════════════════════════════════════════

export interface Repository {
  id: string;
  name: string;
  defaultBranch: string;
  size: number;
  remoteUrl: string;
  sshUrl: string;
  webUrl: string;
  isDisabled: boolean;
  project: { id: string; name: string };
}

export interface Branch {
  name: string;
  objectId: string;
  isBaseVersion: boolean;
  aheadCount: number;
  behindCount: number;
  commit?: { committer?: { name: string; date: string } };
}

export interface PullRequest {
  pullRequestId: number;
  title: string;
  description: string;
  status: string;
  createdBy: { displayName: string; uniqueName: string };
  creationDate: string;
  closedDate?: string;
  sourceRefName: string;
  targetRefName: string;
  mergeStatus: string;
  isDraft: boolean;
  reviewers: Array<{ id: string; displayName: string; uniqueName?: string; vote: number; isRequired?: boolean }>;
  url: string;
  repository?: { id: string; name: string; webUrl?: string; project?: { name: string } };
  lastMergeSourceCommit?: { commitId: string };
  autoCompleteSetBy?: { displayName: string };
  completionOptions?: { mergeStrategy?: string; deleteSourceBranch?: boolean };
  labels?: Array<{ name: string }>;
}

export interface PullRequestComment {
  id: number;
  parentCommentId: number;
  author: { displayName: string };
  content?: string;
  publishedDate: string;
  commentType: string;
  isDeleted?: boolean;
}

export interface PullRequestThread {
  id: number;
  status?: string;
  publishedDate: string;
  isDeleted: boolean;
  threadContext?: {
    filePath: string;
    rightFileStart?: { line: number };
    leftFileStart?: { line: number };
  } | null;
  comments: PullRequestComment[];
}

export interface PullRequestChange {
  changeType: string;
  item: { path: string; isFolder?: boolean };
  originalPath?: string;
}

export interface GitCommit {
  commitId: string;
  comment: string;
  author: { name: string; email: string; date: string };
  committer: { name: string; email: string; date: string };
  remoteUrl: string;
}

// ═════════════════════════════════════════════════════════════════════════════
// Pipelines & Builds
// ═════════════════════════════════════════════════════════════════════════════

export interface Pipeline {
  id: number;
  name: string;
  folder: string;
  revision: number;
  url: string;
}

export interface Build {
  id: number;
  buildNumber: string;
  status: string;
  result: string | null;
  queueTime: string;
  startTime?: string;
  finishTime?: string;
  sourceBranch: string;
  sourceVersion: string;
  requestedBy: { displayName: string; uniqueName: string };
  requestedFor: { displayName: string; uniqueName: string };
  definition: { id: number; name: string };
  project: { name: string };
  url: string;
  _links: { web: { href: string } };
}

export interface BuildTimeline {
  id: string;
  records: Array<{
    id: string;
    parentId: string | null;
    type: string;
    name: string;
    state: string;
    result: string | null;
    startTime?: string;
    finishTime?: string;
    errorCount: number;
    warningCount: number;
    log?: { id: number } | null;
    issues?: Array<{ type: string; message: string }> | null;
  }>;
}

// ═════════════════════════════════════════════════════════════════════════════
// Releases
// ═════════════════════════════════════════════════════════════════════════════

export interface ReleaseDefinition {
  id: number;
  name: string;
  path: string;
  releaseNameFormat: string;
  environments: Array<{ id: number; name: string; rank: number }>;
  modifiedOn: string;
  url: string;
}

export interface Release {
  id: number;
  name: string;
  status: string;
  createdOn: string;
  modifiedOn: string;
  createdBy: { displayName: string; uniqueName: string };
  environments: Array<{
    id: number;
    name: string;
    status: string;
    deploySteps: Array<{
      id: number;
      deploymentId: number;
      attempt: number;
      status: string;
      requestedOn: string;
      lastModifiedOn: string;
    }>;
  }>;
  releaseDefinition: { id: number; name: string };
  artifacts: Array<{
    alias: string;
    type: string;
    definitionReference: Record<string, { id: string; name: string }>;
  }>;
  url: string;
  _links: { web: { href: string } };
}

// ═════════════════════════════════════════════════════════════════════════════
// Profile & Project
// ═════════════════════════════════════════════════════════════════════════════

export interface ProjectInfo {
  id: string;
  name: string;
  description: string;
  url: string;
  state: string;
  visibility: string;
  lastUpdateTime: string;
  capabilities?: {
    versioncontrol: { sourceControlType: string };
    processTemplate: { templateName: string; templateTypeId: string };
  };
  defaultTeam?: { id: string; name: string };
}

// ═════════════════════════════════════════════════════════════════════════════
// Internal helpers
// ═════════════════════════════════════════════════════════════════════════════

type PatchOp = {
  op: "add" | "replace" | "remove" | "test";
  path: string;
  value?: unknown;
};

function field(name: string, value: unknown): PatchOp {
  return { op: "add", path: `/fields/${name}`, value };
}

/**
 * Minimal field set for list/search views — everything `fmtWI` renders, nothing
 * more. Fetching these via `fields=` instead of `$expand=all` cuts the response
 * payload by an order of magnitude (no rich-text bodies, no relations), making
 * list calls both faster and far lighter on context.
 */
export const LIST_FIELDS = [
  "System.Id",
  "System.Title",
  "System.WorkItemType",
  "System.State",
  "System.AssignedTo",
  "System.IterationPath",
  "Microsoft.VSTS.Scheduling.StoryPoints",
  "Microsoft.VSTS.Common.Priority",
] as const;

const MAX_IMAGE = 3_750_000; // bytes. Base64 makes that 5 MB, the most a model accepts

/** Max work-item IDs fetched per WIQL query when paginating (IDs are cheap). */
const WIQL_ID_CAP = 500;

// Azure DevOps throttles aggressively and sometimes answers with a gateway error. Both pass.
const RETRYABLE = new Set([429, 502, 503, 504]);

/**
 * Escape a value for safe interpolation into a single-quoted WIQL string
 * literal. WIQL escapes a quote by doubling it. Prevents a stray apostrophe in
 * a keyword (e.g. "user's bug") from breaking the query or injecting clauses.
 */
function wiqlEsc(value: string): string {
  return value.replace(/'/g, "''");
}

const enc = encodeURIComponent;
const withRefsHeads = (branch: string) => (branch.startsWith("refs/") ? branch : `refs/heads/${branch}`);
const isSha = (ref: string) => /^[0-9a-f]{40}$/i.test(ref);

/** Work item HTML can embed images from anywhere, so credentials only go to DevOps hosts. */
function isAzureHost(url: string): boolean {
  const { protocol, hostname } = new URL(url);
  return protocol === "https:" && /(^|\.)(dev\.azure\.com|visualstudio\.com)$/i.test(hostname);
}

const version = (ref?: string): Record<string, string> => ref ? {
  "versionDescriptor.version": ref.replace(/^refs\/heads\//, ""),
  "versionDescriptor.versionType": isSha(ref) ? "commit" : "branch",
} : {};

/** "\\Proj\\Iteration\\Sprint 1" → "Proj\\Sprint 1", the form work item fields take. */
const fieldPath = (path: string) => path.replace(/^\\/, "").replace(/^([^\\]+)\\(?:Area|Iteration)(?=\\|$)/, "$1");

/** Turn a failed response into one readable line. */
async function check(res: Response, method: string, url: string): Promise<void> {
  // Bad credentials get a 203 with the HTML sign-in page instead of a 401
  if (res.status === 203) throw new ApiError(401, "Azure DevOps did not accept the credentials");
  if (res.ok) return;
  const body = await res.text();
  let message = body.replace(/<[^>]+>/g, " ").replace(/\s+/g, " ").slice(0, 300);
  try { message = (JSON.parse(body) as { message?: string }).message ?? message; } catch { /* not JSON */ }
  const path = decodeURIComponent(new URL(url).pathname).replace(/^.*?\/_apis\//, "");
  throw new ApiError(res.status, `${message || res.statusText} (${res.status} on ${method} ${path})`);
}

// ═════════════════════════════════════════════════════════════════════════════
// Client
// ═════════════════════════════════════════════════════════════════════════════

export class AzureDevOpsClient {
  // Auth is part of every request, added in request()
  private readonly headers = { "Content-Type": "application/json", Accept: "application/json" };
  readonly cache = new Cache();

  constructor(private readonly session: AuthSession) {}

  // Read from the session each time: sign_in can change the account while running
  private get cfg(): StoredAuth { return this.session.ado; }
  private get base(): string { return `https://dev.azure.com/${enc(this.cfg.org)}`; }
  private get vsrmBase(): string { return `https://vsrm.dev.azure.com/${enc(this.cfg.org)}`; }

  get org(): string { return this.cfg.org; }
  get project(): string | undefined { return this.cfg.project; }
  get fromEnv(): boolean { return this.session.fromEnv; }

  // ── Links for people ───────────────────────────────────────────────────────

  // Items can belong to another project than the active one, so the link uses their own
  workItemUrl(wi: WorkItem): string {
    return `${this.base}/${enc(String(wi.fields["System.TeamProject"] ?? this.requireProject()))}/_workitems/edit/${wi.id}`;
  }
  pullRequestUrl(pr: PullRequest, repo = pr.repository): string {
    return `${this.base}/${enc(repo?.project?.name ?? this.requireProject())}/_git/${enc(repo?.name ?? "")}/pullrequest/${pr.pullRequestId}`;
  }

  /** Throws a friendly error if no project has been selected yet. */
  private requireProject(): string {
    if (!this.cfg.project) {
      throw new Error(
        "No project selected. Call switch_project to pick one from your org.",
      );
    }
    return this.cfg.project;
  }

  /** Persist a newly selected project into the stored auth file. */
  async setProject(project: string): Promise<void> {
    await this.session.setProject(project);
    this.cache.invalidate(); // stale project context
  }

  // ── HTTP primitives ────────────────────────────────────────────────────────

  /**
   * One API call: adds credentials, renews them once when rejected, and waits out short
   * failures. Writes are only repeated on 429, where nothing happened yet. After a dropped
   * connection the write may have gone through, and a repeat would duplicate it.
   */
  private async request(url: string, init: RequestInit = {}, isRead = !init.method): Promise<Response> {
    let auth = isAzureHost(url) ? await this.session.adoHeader() : undefined;
    let renewed = false;
    for (let attempt = 0; ; attempt++) {
      let res: Response | undefined;
      try {
        res = await send(url, {
          ...init,
          headers: { ...(init.headers as Record<string, string>), ...(auth ? { Authorization: auth } : {}) },
        }, isRead);
      } catch (e) {
        if (!isRead || attempt >= MAX_RETRIES || (e as NetworkError).timedOut) throw e;
      }
      if (res && (res.status === 401 || res.status === 203) && auth && !renewed) {
        renewed = true;
        const fresh = await this.session.renewAdo(auth);
        if (fresh) { auth = fresh; attempt--; continue; }
      }
      if (res && !(res.status === 429 || (isRead && RETRYABLE.has(res.status)))) return res;
      const wait = retryDelay(res, attempt);
      if (res && (attempt >= MAX_RETRIES || wait === undefined)) {
        if (res.status === 429) throw new ApiError(429, `Azure DevOps is throttling this account. Try again in ${res.headers.get("retry-after") ?? 60}s`);
        return res;
      }
      await sleep(wait!);
    }
  }

  private async json<T>(method: string, url: string, body?: unknown, opts: { contentType?: string; isRead?: boolean } = {}): Promise<T> {
    const init: RequestInit | undefined = method === "GET" ? { headers: this.headers } : {
      method,
      headers: { ...this.headers, ...(opts.contentType ? { "Content-Type": opts.contentType } : {}) },
      ...(body !== undefined ? { body: JSON.stringify(body) } : {}),
    };
    const res = await this.request(url, init, opts.isRead);
    await check(res, method, url);
    const text = await res.text();
    try {
      return (text ? JSON.parse(text) : undefined) as T;
    } catch {
      throw new Error(`Azure DevOps answered ${method} ${new URL(url).pathname} with a web page instead of data. A proxy or sign-in page may be in the way`);
    }
  }

  private get<T>(url: string) { return this.json<T>("GET", url); }
  private post<T>(url: string, body: unknown, isRead?: boolean) { return this.json<T>("POST", url, body, { isRead }); }
  private patch<T>(url: string, body: unknown, contentType?: string) { return this.json<T>("PATCH", url, body, { contentType }); }
  private put<T>(url: string, body: unknown) { return this.json<T>("PUT", url, body); }
  private del(url: string) { return this.json<void>("DELETE", url); }

  // URL builders — all call requireProject() so callers don't need to
  private apis(path: string) {
    return `${this.base}/${enc(this.requireProject())}/_apis/${path}`;
  }
  private tapis(team: string, path: string) {
    return `${this.base}/${enc(this.requireProject())}/${enc(team)}/_apis/${path}`;
  }
  private rmapis(path: string) {
    return `${this.vsrmBase}/${enc(this.requireProject())}/_apis/${path}`;
  }

  // ═══════════════════════════════════════════════════════════════════════════
  // PROFILE & PERMISSIONS
  // ═══════════════════════════════════════════════════════════════════════════

  async getProjectInfo(): Promise<ProjectInfo> {
    const p = this.requireProject();
    return this.cache.getOrFetch(`project:${p}`, TTL.STABLE, () =>
      this.get<ProjectInfo>(
        `${this.base}/_apis/projects/${encodeURIComponent(p)}?includeCapabilities=true&api-version=7.1`,
      ),
    );
  }

  /** Download any URL (auth is only sent to Azure DevOps hosts) — used to fetch inline images from work item HTML. */
  async downloadAttachment(url: string): Promise<{ data: string; mimeType: string } | null> {
    try {
      const res = await this.request(url, {
        headers: { Accept: "*/*" },
      });
      if (!res.ok) return null;
      // By content: attachments often come as application/octet-stream, which no client displays
      const bytes = Buffer.from(await res.arrayBuffer());
      const { type } = sniff(bytes);
      if (!/^image\/(png|jpeg|gif|webp)$/.test(type) || bytes.length > MAX_IMAGE) return null;
      return { data: bytes.toString("base64"), mimeType: type };
    } catch {
      return null;
    }
  }

  async listProjects(): Promise<ProjectInfo[]> {
    return this.cache.getOrFetch("projects", TTL.SPRINT, async () => (await this.get<{ value: ProjectInfo[] }>(
      `${this.base}/_apis/projects?$top=1000&api-version=7.1`,
    )).value);
  }

  async checkPermissions(): Promise<Array<{ label: string; ok: boolean; msg: string }>> {
    const probe = async (label: string, fn: () => Promise<unknown>) => {
      try {
        await fn();
        return { label, ok: true, msg: "✅ allowed" };
      } catch (e) {
        const msg = e instanceof Error ? e.message : String(e);
        const code = String(e instanceof ApiError ? e.status : "");
        return {
          label,
          ok: false,
          msg:
            code === "401"
              ? "❌ unauthorized (invalid PAT or expired)"
              : code === "403"
                ? "⛔ forbidden (PAT missing this scope)"
                : code === "404"
                  ? "⚠️  not found (wrong org/project name?)"
                  : `❌ ${msg.slice(0, 80)}`,
        };
      }
    };

    const results = await Promise.all([
      probe("identity", () => this.getMe()),
      probe("workItems", () =>
        this.queryWiql(
          `SELECT [System.Id] FROM WorkItems WHERE [System.TeamProject] = '${wiqlEsc(this.requireProject())}'`, 1,
        ),
      ),
      probe("builds", () => this.listPipelines()),
      probe("releases", () => this.get(this.rmapis("release/definitions?$top=1&api-version=7.1"))),
      probe("repos", () => this.listRepositories()),
      probe("boards", () => this.listTeams()),
    ]);

    return results;
  }

  // ═══════════════════════════════════════════════════════════════════════════
  // WORK ITEM TYPES & FIELDS
  // ═══════════════════════════════════════════════════════════════════════════

  async listWorkItemTypes(): Promise<WorkItemType[]> {
    return this.cache.getOrFetch(`types:${this.requireProject()}`, TTL.STABLE, async () => {
      const res = await this.get<{ value: WorkItemType[] }>(this.apis("wit/workitemtypes?api-version=7.1"));
      // The full answer is over 500 KB, nearly all of it form layouts
      return res.value.filter((t) => !t.isDisabled).map(({ name, states }) => ({ name, states }) as WorkItemType);
    });
  }

  // ═══════════════════════════════════════════════════════════════════════════
  // WORK ITEMS — CRUD
  // ═══════════════════════════════════════════════════════════════════════════

  async createWorkItem(input: WorkItemCreate): Promise<WorkItem> {
    const ops: PatchOp[] = [field("System.Title", input.title)];

    if (input.description)
      ops.push(field("System.Description", input.description));
    if (input.assignedTo)
      ops.push(field("System.AssignedTo", input.assignedTo));
    if (input.priority !== undefined)
      ops.push(field("Microsoft.VSTS.Common.Priority", input.priority));
    if (input.tags) ops.push(field("System.Tags", input.tags));
    if (input.iterationPath)
      ops.push(field("System.IterationPath", input.iterationPath));
    if (input.areaPath) ops.push(field("System.AreaPath", input.areaPath));
    if (input.state) ops.push(field("System.State", input.state));
    if (input.storyPoints !== undefined)
      ops.push(
        field("Microsoft.VSTS.Scheduling.StoryPoints", input.storyPoints),
      );
    if (input.remainingWork !== undefined)
      ops.push(
        field("Microsoft.VSTS.Scheduling.RemainingWork", input.remainingWork),
      );
    if (input.originalEstimate !== undefined)
      ops.push(
        field(
          "Microsoft.VSTS.Scheduling.OriginalEstimate",
          input.originalEstimate,
        ),
      );
    if (input.acceptanceCriteria)
      ops.push(
        field(
          "Microsoft.VSTS.Common.AcceptanceCriteria",
          input.acceptanceCriteria,
        ),
      );
    if (input.startDate)
      ops.push(field("Microsoft.VSTS.Scheduling.StartDate", input.startDate));
    if (input.targetDate)
      ops.push(field("Microsoft.VSTS.Scheduling.TargetDate", input.targetDate));
    if (input.reproSteps)
      ops.push(field("Microsoft.VSTS.TCM.ReproSteps", input.reproSteps));
    if (input.systemInfo)
      ops.push(field("Microsoft.VSTS.TCM.SystemInfo", input.systemInfo));
    if (input.activity)
      ops.push(field("Microsoft.VSTS.Common.Activity", input.activity));
    if (input.parentId) {
      ops.push({
        op: "add",
        path: "/relations/-",
        value: {
          rel: "System.LinkTypes.Hierarchy-Reverse",
          url: this.apis(`wit/workItems/${input.parentId}`),
        },
      });
    }

    for (const [k, v] of Object.entries(input.fields ?? {})) ops.push(field(k, v));

    const type = encodeURIComponent(input.type);
    return this.changing([input.parentId], this.patch<WorkItem>(
      this.apis(`wit/workitems/$${type}?api-version=7.1`),
      ops,
      "application/json-patch+json",
    ));
  }

  /** Run a write, then drop cached copies. Also when it fails: it may have reached the server. */
  private async changing<T>(ids: Array<number | undefined>, write: Promise<T>): Promise<T> {
    try {
      return await write;
    } finally {
      for (const id of ids) if (id) this.cache.invalidate(`wi:${id}`);
      this.cache.invalidate("wiql");
    }
  }

  async getWorkItem(id: number): Promise<WorkItem> {
    return this.cache.getOrFetch(`wi:${id}`, TTL.LIVE, () =>
      this.get<WorkItem>(this.apis(`wit/workitems/${id}?$expand=all&api-version=7.1`)),
    );
  }

  async updateWorkItem(input: WorkItemUpdate): Promise<WorkItem> {
    const ops: PatchOp[] = [];

    if (input.title) ops.push(field("System.Title", input.title));
    if (input.description !== undefined)
      ops.push(field("System.Description", input.description));
    if (input.reproSteps !== undefined)
      ops.push(field("Microsoft.VSTS.TCM.ReproSteps", input.reproSteps));
    if (input.assignedTo !== undefined)
      ops.push(field("System.AssignedTo", input.assignedTo));
    if (input.priority !== undefined)
      ops.push(field("Microsoft.VSTS.Common.Priority", input.priority));
    if (input.tags !== undefined) ops.push(field("System.Tags", input.tags));
    if (input.state) ops.push(field("System.State", input.state));
    if (input.iterationPath)
      ops.push(field("System.IterationPath", input.iterationPath));
    if (input.areaPath) ops.push(field("System.AreaPath", input.areaPath));
    if (input.storyPoints !== undefined)
      ops.push(
        field("Microsoft.VSTS.Scheduling.StoryPoints", input.storyPoints),
      );
    if (input.remainingWork !== undefined)
      ops.push(
        field("Microsoft.VSTS.Scheduling.RemainingWork", input.remainingWork),
      );
    if (input.originalEstimate !== undefined)
      ops.push(
        field(
          "Microsoft.VSTS.Scheduling.OriginalEstimate",
          input.originalEstimate,
        ),
      );
    if (input.completedWork !== undefined)
      ops.push(
        field("Microsoft.VSTS.Scheduling.CompletedWork", input.completedWork),
      );
    if (input.acceptanceCriteria !== undefined)
      ops.push(
        field(
          "Microsoft.VSTS.Common.AcceptanceCriteria",
          input.acceptanceCriteria,
        ),
      );
    if (input.startDate)
      ops.push(field("Microsoft.VSTS.Scheduling.StartDate", input.startDate));
    if (input.targetDate)
      ops.push(field("Microsoft.VSTS.Scheduling.TargetDate", input.targetDate));
    if (input.comment)
      ops.push({
        op: "add",
        path: "/fields/System.History",
        value: input.comment,
      });
    for (const [k, v] of Object.entries(input.fields ?? {})) ops.push(field(k, v));

    let oldParent: number | undefined;
    if (input.parentId !== undefined) {
      this.cache.invalidate(`wi:${input.id}`); // positions below must be current
      const { relations = [], rev } = await this.getWorkItem(input.id);
      const at = relations.findIndex((r) => r.rel === "System.LinkTypes.Hierarchy-Reverse");
      const parentNow = at >= 0 ? Number(relations[at]!.url.split("/").pop()) : 0;
      if (parentNow === input.parentId) {
        if (!ops.length) throw new Error(input.parentId ? `#${input.parentId} already is the parent of #${input.id}.` : `#${input.id} has no parent to remove.`);
      } else if (at >= 0) {
        oldParent = parentNow;
        // Relations are removed by position, so refuse if someone edited in between
        ops.unshift({ op: "test", path: "/rev", value: rev });
        ops.push({ op: "remove", path: `/relations/${at}` });
      }
      if (input.parentId && parentNow !== input.parentId) {
        ops.push({ op: "add", path: "/relations/-", value: {
          rel: "System.LinkTypes.Hierarchy-Reverse", url: this.apis(`wit/workItems/${input.parentId}`),
        } });
      }
    }
    if (!ops.length) throw new Error("Nothing to update. Pass at least one field to change.");

    return this.changing([input.id, input.parentId, oldParent], this.patch<WorkItem>(
      this.apis(`wit/workitems/${input.id}?api-version=7.1`),
      ops,
      "application/json-patch+json",
    ));
  }

  async deleteWorkItem(id: number, destroy = false): Promise<void> {
    await this.changing([id], this.del(this.apis(`wit/workitems/${id}?destroy=${destroy}&api-version=7.1`)));
  }

  /**
   * Batch-fetch work items by ID. Pass `fields` to project only specific fields
   * (much smaller payload); omit it for the full `$expand=all` view (all fields
   * + relations) used by detail views. Results preserve the requested ID order.
   */
  async listWorkItemsById(
    ids: number[],
    opts: { fields?: readonly string[] } = {},
  ): Promise<WorkItem[]> {
    if (ids.length === 0) return [];
    const select = opts.fields?.length
      ? `fields=${opts.fields.join(",")}&errorPolicy=omit`
      : "$expand=all";
    const chunks: number[][] = [];
    for (let i = 0; i < ids.length; i += 200) chunks.push(ids.slice(i, i + 200));
    const pages = await Promise.all(
      chunks.map((c) =>
        this.get<{ value: WorkItem[] }>(
          this.apis(`wit/workitems?ids=${c.join(",")}&${select}&api-version=7.1`),
        ).then((r) => r.value),
      ),
    );
    const all = pages.flat();
    // The batch endpoint may not honor request order — re-sort to match `ids`.
    const byId = new Map(all.map((w) => [w.id, w]));
    return ids.map((id) => byId.get(id)).filter((w): w is WorkItem => w != null);
  }

  /** Build the WIQL for list_work_items. Every filter combines with every other. */
  buildListWiql(opts: {
    assignedTo?: string; // "me", an email, a display name, or "" for unassigned
    openOnly?: boolean;
    currentSprint?: boolean;
    state?: string;
    type?: string;
    keyword?: string;
    parentId?: number;
  }): string {
    const eq = (f: string, v: string) => `[${f}] = '${wiqlEsc(v)}'`;
    const clauses = [eq("System.TeamProject", this.requireProject())];
    if (opts.assignedTo !== undefined) {
      clauses.push(opts.assignedTo.toLowerCase() === "me" ? "[System.AssignedTo] = @me" : eq("System.AssignedTo", opts.assignedTo));
    }
    if (opts.openOnly) clauses.push("[System.State] NOT IN ('Closed', 'Done', 'Completed', 'Removed')");
    if (opts.currentSprint) clauses.push("[System.IterationPath] = @CurrentIteration");
    if (opts.state) clauses.push(eq("System.State", opts.state));
    if (opts.type) clauses.push(eq("System.WorkItemType", opts.type));
    if (opts.parentId) clauses.push(`[System.Parent] = ${Math.floor(opts.parentId)}`);
    if (opts.keyword) {
      const kw = wiqlEsc(opts.keyword);
      clauses.push(`([System.Title] CONTAINS '${kw}' OR [System.Description] CONTAINS '${kw}')`);
    }
    return `SELECT [System.Id] FROM WorkItems WHERE ${clauses.join(" AND ")} ORDER BY [System.ChangedDate] DESC`;
  }

  /**
   * Run a WIQL query and return the matching IDs, cached briefly so paging
   * through a result set doesn't re-hit the API on every page turn.
   */
  async queryWiqlIds(wiql: string, cap = WIQL_ID_CAP): Promise<number[]> {
    return this.cache.getOrFetch(`wiql:${cap}:${wiql}`, TTL.LIVE, async () => {
      const r = await this.queryWiql(wiql, cap);
      // Link queries answer with pairs instead of a flat list
      const ids = r.workItems?.map((w) => w.id) ?? r.workItemRelations?.flatMap((l) => (l.target ? [l.target.id] : [])) ?? [];
      return [...new Set(ids)];
    });
  }

  /**
   * Paginated work-item fetch: query IDs once (cheap + cached), slice to the
   * requested page, then hydrate ONLY that page with the compact field set.
   * Returns the page plus the total match count for "showing X of N" output.
   */
  async pagedWorkItems(
    wiql: string,
    opts: { skip?: number; top?: number; fields?: readonly string[] } = {},
  ): Promise<{ items: WorkItem[]; total: number; skip: number; capped: boolean }> {
    const ids = await this.queryWiqlIds(wiql);
    const skip = Math.max(0, opts.skip ?? 0);
    const top = Math.max(1, opts.top ?? 15);
    const page = ids.slice(skip, skip + top);
    const items = await this.listWorkItemsById(page, {
      fields: opts.fields ?? LIST_FIELDS,
    });
    return { items, total: ids.length, skip, capped: ids.length >= WIQL_ID_CAP };
  }

  async listWorkItems(filter: Parameters<AzureDevOpsClient["buildListWiql"]>[0], top = 30): Promise<WorkItem[]> {
    return (await this.pagedWorkItems(this.buildListWiql(filter), { top })).items;
  }

  // ── Comments ───────────────────────────────────────────────────────────────

  async listComments(workItemId: number): Promise<WorkItemComment[]> {
    return this.cache.getOrFetch(`wi:${workItemId}:comments`, TTL.LIVE, async () => {
      const all: WorkItemComment[] = [];
      let next: string | undefined;
      do {
        const res: { comments: WorkItemComment[]; continuationToken?: string } = await this.get(
          this.apis(`wit/workItems/${workItemId}/comments?$top=200${next ? `&continuationToken=${enc(next)}` : ""}&api-version=7.1-preview.3`),
        );
        all.push(...res.comments);
        next = res.continuationToken;
      } while (next);
      return all;
    });
  }

  private commentUrl(workItemId: number, commentId?: number) {
    return this.apis(`wit/workItems/${workItemId}/comments${commentId ? `/${commentId}` : ""}?api-version=7.1-preview.3`);
  }

  addComment(id: number, text: string): Promise<WorkItemComment> {
    return this.changing([id], this.post<WorkItemComment>(this.commentUrl(id), { text }));
  }

  updateComment(id: number, commentId: number, text: string): Promise<WorkItemComment> {
    return this.changing([id], this.patch<WorkItemComment>(this.commentUrl(id, commentId), { text }));
  }

  async deleteComment(id: number, commentId: number): Promise<void> {
    await this.changing([id], this.del(this.commentUrl(id, commentId)));
  }

  // ── History / revisions ────────────────────────────────────────────────────

  async getWorkItemHistory(id: number): Promise<
    Array<{
      rev: number;
      revisedDate: string;
      revisedBy?: { displayName: string };
      fields: Record<string, { oldValue?: unknown; newValue?: unknown }>;
    }>
  > {
    // The "updates" endpoint returns per-revision field diffs (old→new),
    // which is what a change history should show — far smaller than full
    // "revisions" snapshots.
    type Update = {
      rev: number;
      revisedDate: string;
      revisedBy?: { displayName: string };
      fields?: Record<string, { oldValue?: unknown; newValue?: unknown }>;
    };
    const updates: Update[] = [];
    for (;;) { // oldest first, 200 at a time
      const { value } = await this.get<{ value: Update[] }>(
        this.apis(`wit/workitems/${id}/updates?$top=200&$skip=${updates.length}&api-version=7.1`),
      );
      updates.push(...value);
      if (value.length < 200) break;
    }
    return updates.map((u) => ({
      rev: u.rev,
      revisedDate: u.revisedDate,
      revisedBy: u.revisedBy,
      fields: u.fields ?? {},
    }));
  }

  // ── Links ──────────────────────────────────────────────────────────────────

  async linkWorkItems(
    sourceId: number,
    targetId: number,
    linkType: string,
    comment?: string,
  ): Promise<WorkItem> {
    const ops: PatchOp[] = [
      {
        op: "add",
        path: "/relations/-",
        value: {
          rel: linkType,
          url: this.apis(`wit/workItems/${targetId}`),
          attributes: comment ? { comment } : {},
        },
      },
    ];
    return this.changing([sourceId, targetId], this.patch<WorkItem>(
      this.apis(`wit/workitems/${sourceId}?api-version=7.1`),
      ops,
      "application/json-patch+json",
    ));
  }

  // ═══════════════════════════════════════════════════════════════════════════
  // WORK ITEMS — QUERIES
  // ═══════════════════════════════════════════════════════════════════════════

  async queryWiql(wiql: string, top = 200): Promise<QueryResult> {
    return this.post<QueryResult>(
      this.apis(`wit/wiql?$top=${top}&api-version=7.1`),
      { query: wiql },
      true,
    );
  }

  // ═══════════════════════════════════════════════════════════════════════════
  // TEAMS & MEMBERS
  // ═══════════════════════════════════════════════════════════════════════════

  async listTeams(): Promise<Team[]> {
    const project = this.requireProject();
    return this.cache.getOrFetch(`teams:${project}`, TTL.SETUP, async () => {
      const res = await this.get<{ value: Team[] }>(
        `${this.base}/_apis/projects/${encodeURIComponent(project)}/teams?api-version=7.1`,
      );
      return res.value;
    });
  }

  /** Team name as Azure DevOps spells it. Defaults to the project's default team. */
  async resolveTeam(name?: string): Promise<string> {
    if (name) return pick("teams", await this.listTeams(), (t) => t.name, name).name;
    const project = await this.getProjectInfo();
    const team = project.defaultTeam?.name ?? (await this.listTeams())[0]?.name;
    if (!team) throw new Error("This project has no teams");
    return team;
  }

  async getTeamMembers(team: string): Promise<TeamMember[]> {
    const project = this.requireProject();
    return this.cache.getOrFetch(`members:${team}`, TTL.SPRINT, async () => (await this.get<{ value: TeamMember[] }>(
      `${this.base}/_apis/projects/${enc(project)}/teams/${enc(team)}/members?$top=500&api-version=7.1`,
    )).value);
  }

  // ═══════════════════════════════════════════════════════════════════════════
  // ITERATIONS / SPRINTS
  // ═══════════════════════════════════════════════════════════════════════════

  async listIterations(team: string): Promise<Iteration[]> {
    return this.cache.getOrFetch(`iters:${this.cfg.project}:${team}`, TTL.SETUP, async () => {
      const res = await this.get<{ value: Iteration[] }>(
        this.tapis(team, "work/teamsettings/iterations?api-version=7.1"),
      );
      return res.value;
    });
  }

  async getCurrentIteration(team: string): Promise<Iteration | null> {
    return this.cache.getOrFetch(`sprint:${this.cfg.project}:${team}`, TTL.SPRINT, async () => {
      const res = await this.get<{ value: Iteration[] }>(
        this.tapis(team, "work/teamsettings/iterations?$timeframe=current&api-version=7.1"),
      );
      return res.value[0] ?? null;
    });
  }

  async listTeamCapacities(
    team: string,
    iterationId?: string,
  ): Promise<TeamCapacity[]> {
    const iterId = iterationId ?? (await this.getCurrentIteration(team))?.id;
    if (!iterId) return [];
    const res = await this.get<{ teamMembers?: TeamCapacity[] }>(
      this.tapis(
        team,
        `work/teamsettings/iterations/${encodeURIComponent(iterId)}/capacities?api-version=7.1`,
      ),
    );
    return res.teamMembers ?? [];
  }

  // ═══════════════════════════════════════════════════════════════════════════
  // BOARDS
  // ═══════════════════════════════════════════════════════════════════════════

  async listBoards(team: string): Promise<Array<{ id: string; name: string; url: string }>> {
    return this.cache.getOrFetch(`boards:${team}`, TTL.SETUP, async () => (await this.get<{
      value: Array<{ id: string; name: string; url: string }>;
    }>(this.tapis(team, "work/boards?api-version=7.1"))).value);
  }

  async getBoard(team: string, boardId: string): Promise<{ id: string; name: string; columns: BoardColumn[] }> {
    return this.cache.getOrFetch(`boards:${team}:${boardId}`, TTL.SPRINT, () =>
      this.get(this.tapis(team, `work/boards/${boardId}?api-version=7.1`)));
  }

  // ═══════════════════════════════════════════════════════════════════════════
  // BACKLOG
  // ═══════════════════════════════════════════════════════════════════════════

  /** One page of the backlog, in priority order. Order is the only thing that needs every ID. */
  async getBacklog(
    team: string, level = "Microsoft.RequirementCategory", skip = 0, top = 15,
  ): Promise<{ items: WorkItem[]; total: number }> {
    const ids = await this.cache.getOrFetch(`wiql:backlog:${team}:${level}`, TTL.LIVE, async () => {
      const { workItems } = await this.get<{ workItems: Array<{ target: { id: number } }> }>(
        this.tapis(team, `work/backlogs/${enc(level)}/workItems?api-version=7.1`),
      );
      return workItems.map((w) => w.target.id);
    });
    return { items: await this.listWorkItemsById(ids.slice(skip, skip + top), { fields: LIST_FIELDS }), total: ids.length };
  }

  // ═══════════════════════════════════════════════════════════════════════════
  // AREA & ITERATION PATHS
  // ═══════════════════════════════════════════════════════════════════════════

  async listAreaPaths(): Promise<
    Array<{ id: string; name: string; path: string; hasChildren: boolean }>
  > {
    return this.cache.getOrFetch(`areas:${this.cfg.project}`, TTL.SETUP, async () => {
      type Node = { id: string; name: string; path: string; hasChildren: boolean; children?: Node[] };
      const root = await this.get<Node>(
        this.apis("wit/classificationnodes/areas?$depth=5&api-version=7.1"),
      );
      const acc: Node[] = [];
      const flatten = (n: Node) => { acc.push(n); n.children?.forEach(flatten); };
      flatten(root);
      return acc.map((n) => ({ id: n.id, name: n.name, path: fieldPath(n.path), hasChildren: n.hasChildren }));
    });
  }

  async listIterationPaths(): Promise<
    Array<{ id: string; name: string; path: string; startDate?: string; finishDate?: string }>
  > {
    return this.cache.getOrFetch(`iterations:${this.cfg.project}`, TTL.SETUP, async () => {
      type Node = {
        id: string; name: string; path: string; hasChildren: boolean;
        attributes?: { startDate?: string; finishDate?: string }; children?: Node[];
      };
      const root = await this.get<Node>(
        this.apis("wit/classificationnodes/iterations?$depth=5&api-version=7.1"),
      );
      const acc: Node[] = [];
      const flatten = (n: Node) => { acc.push(n); n.children?.forEach(flatten); };
      flatten(root);
      return acc.map((n) => ({
        id: n.id, name: n.name, path: fieldPath(n.path),
        startDate: n.attributes?.startDate, finishDate: n.attributes?.finishDate,
      }));
    });
  }

  // ═══════════════════════════════════════════════════════════════════════════
  // REPOSITORIES
  // ═══════════════════════════════════════════════════════════════════════════

  async listRepositories(): Promise<Repository[]> {
    return this.cache.getOrFetch(`repos:${this.cfg.project}`, TTL.SPRINT, async () => {
      const res = await this.get<{ value: Repository[] }>(
        this.apis("git/repositories?api-version=7.1"),
      );
      return res.value;
    });
  }

  /** Repo by name or ID, forgiving about case. Optional when the project has only one. */
  async resolveRepo(name?: string): Promise<Repository> {
    const repos = await this.listRepositories();
    if (!name) {
      if (repos.length === 1) return repos[0]!;
      throw new Error(`Pass repo. Available: ${repos.map((r) => r.name).join(", ") || "none"}`);
    }
    return repos.find((r) => r.id === name) ?? pick("repos", repos, (r) => r.name, name);
  }

  /** Default branch first, then the most recently committed. */
  async listBranches(repoId: string): Promise<Branch[]> {
    return this.cache.getOrFetch(`branches:${repoId}`, TTL.LIVE, async () => {
      const { value } = await this.get<{ value: Branch[] }>(
        this.apis(`git/repositories/${enc(repoId)}/stats/branches?api-version=7.1`),
      );
      const at = (b: Branch) => b.commit?.committer?.date ?? "";
      return value.sort((a, b) => Number(b.isBaseVersion) - Number(a.isBaseVersion) || at(b).localeCompare(at(a)));
    });
  }

  async listCommits(
    repoId: string,
    branch?: string,
    top = 20,
    skip = 0,
  ): Promise<GitCommit[]> {
    const p = new URLSearchParams({
      "api-version": "7.1",
      "searchCriteria.$top": String(top),
    });
    if (skip > 0) p.set("searchCriteria.$skip", String(skip));
    if (branch) {
      p.set("searchCriteria.itemVersion.version", branch);
      if (isSha(branch)) p.set("searchCriteria.itemVersion.versionType", "commit");
    }
    const res = await this.get<{ value: GitCommit[] }>(
      this.apis(`git/repositories/${enc(repoId)}/commits?${p.toString()}`),
    );
    return res.value;
  }

  /** PRs in one repo, or across the project when `repoId` is left out. */
  async listPullRequests(opts: {
    repoId?: string; status: string; top: number; skip: number;
    creatorId?: string; reviewerId?: string; targetBranch?: string;
  }): Promise<PullRequest[]> {
    const p = new URLSearchParams({
      "api-version": "7.1",
      "searchCriteria.status": opts.status,
      "$top": String(opts.top),
      "$skip": String(opts.skip),
    });
    if (opts.creatorId) p.set("searchCriteria.creatorId", opts.creatorId);
    if (opts.reviewerId) p.set("searchCriteria.reviewerId", opts.reviewerId);
    if (opts.targetBranch) p.set("searchCriteria.targetRefName", withRefsHeads(opts.targetBranch));
    const scope = opts.repoId ? `git/repositories/${enc(opts.repoId)}/pullrequests` : "git/pullrequests";
    return (await this.get<{ value: PullRequest[] }>(this.apis(`${scope}?${p}`))).value;
  }

  /** PR IDs are unique in the organization, so the repo is never needed to find one. */
  async getPullRequest(prId: number): Promise<PullRequest> {
    const pr = await this.get<PullRequest>(this.apis(`git/pullrequests/${prId}?api-version=7.1`));
    this.cache.set(`pr-repo:${prId}`, TTL.STABLE, pr.repository!.id);
    return pr;
  }

  async repoOfPullRequest(prId: number): Promise<string> {
    return this.cache.getOrFetch(`pr-repo:${prId}`, TTL.STABLE, async () => (await this.getPullRequest(prId)).repository!.id);
  }

  async createPullRequest(opts: {
    repoId: string;
    title: string;
    sourceBranch: string;
    targetBranch: string;
    description?: string;
    reviewers?: string[];
    isDraft?: boolean;
    workItemIds?: number[];
  }): Promise<PullRequest> {
    const body: Record<string, unknown> = {
      title: opts.title,
      sourceRefName: withRefsHeads(opts.sourceBranch),
      targetRefName: withRefsHeads(opts.targetBranch),
      isDraft: opts.isDraft ?? false,
    };
    if (opts.description) body["description"] = opts.description;
    if (opts.reviewers?.length) {
      const ids = await Promise.all(opts.reviewers.map((r) => this.resolvePerson(r)));
      body["reviewers"] = ids.map((id) => ({ id }));
    }
    if (opts.workItemIds?.length) {
      body["workItemRefs"] = opts.workItemIds.map((id) => ({
        id: String(id),
        url: this.apis(`wit/workItems/${id}`),
      }));
    }
    return this.post<PullRequest>(
      this.apis(`git/repositories/${enc(opts.repoId)}/pullrequests?api-version=7.1`),
      body,
    );
  }

  /** Resolve an email, UPN or display name to an Azure DevOps identity ID. Passes GUIDs through. */
  async resolveIdentityId(who: string): Promise<string> {
    if (/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(who)) return who;
    return this.cache.getOrFetch(`identity:${who.toLowerCase()}`, TTL.STABLE, async () => {
      const p = new URLSearchParams({
        searchFilter: "General",
        filterValue: who,
        queryMembership: "None",
        "api-version": "7.1",
      });
      type Identity = { id: string; providerDisplayName?: string; properties?: Record<string, { $value?: string }> };
      const res = await this.get<{ value: Identity[] }>(
        `https://vssps.dev.azure.com/${enc(this.cfg.org)}/_apis/identities?${p}`,
      );
      const names = (i: Identity) => [i.providerDisplayName, i.properties?.["Account"]?.$value, i.properties?.["Mail"]?.$value];
      const want = who.toLowerCase();
      const exact = res.value.filter((i) => names(i).some((n) => n?.toLowerCase() === want));
      const found = exact.length ? exact : res.value;
      if (!found[0]) throw new Error(`No one in Azure DevOps matches "${who}"`);
      // Guessing here would add the wrong person
      if (found.length > 1) {
        throw new Error(`Several people match "${who}": ${found.map((i) => names(i).filter(Boolean).slice(0, 2).join(" ")).join(", ")}. Use the email.`);
      }
      return found[0].id;
    });
  }

  /** The signed-in user. */
  async getMe(): Promise<{ id: string; name: string; email?: string }> {
    return this.cache.getOrFetch("me", TTL.STABLE, async () => {
      const { authenticatedUser: u } = await this.get<{
        authenticatedUser: { id: string; providerDisplayName?: string; properties?: { Account?: { $value?: string } } };
      }>(`${this.base}/_apis/connectionData`);
      return { id: u.id, name: u.providerDisplayName ?? u.id, email: u.properties?.Account?.$value };
    });
  }

  async resolvePerson(who: string): Promise<string> {
    return who.toLowerCase() === "me" ? (await this.getMe()).id : this.resolveIdentityId(who);
  }

  async updatePullRequest(
    repoId: string,
    prId: number,
    body: Record<string, unknown>,
  ): Promise<PullRequest> {
    return this.patch<PullRequest>(
      this.apis(`git/repositories/${enc(repoId)}/pullrequests/${prId}?api-version=7.1`),
      body,
    );
  }

  async setPullRequestVote(repoId: string, prId: number, vote: number): Promise<void> {
    const me = (await this.getMe()).id;
    await this.put(
      this.apis(`git/repositories/${enc(repoId)}/pullrequests/${prId}/reviewers/${me}?api-version=7.1`),
      { vote },
    );
  }

  /** `vote` is what they already voted: sending 0 would wipe an approval. */
  async addPullRequestReviewer(
    repoId: string, prId: number, personId: string, isRequired = false, vote = 0,
  ): Promise<{ displayName: string }> {
    return this.put<{ displayName: string }>(
      this.apis(`git/repositories/${enc(repoId)}/pullrequests/${prId}/reviewers/${personId}?api-version=7.1`),
      { vote, isRequired },
    );
  }

  async removePullRequestReviewer(repoId: string, prId: number, personId: string): Promise<void> {
    await this.del(
      this.apis(`git/repositories/${enc(repoId)}/pullrequests/${prId}/reviewers/${personId}?api-version=7.1`),
    );
  }

  async listPullRequestThreads(repoId: string, prId: number): Promise<PullRequestThread[]> {
    const res = await this.get<{ value: PullRequestThread[] }>(
      this.apis(`git/repositories/${enc(repoId)}/pullrequests/${prId}/threads?api-version=7.1`),
    );
    return res.value;
  }

  async createPullRequestThread(
    repoId: string,
    prId: number,
    text: string,
    file?: { path: string; line?: number },
  ): Promise<PullRequestThread> {
    const body: Record<string, unknown> = {
      comments: [{ parentCommentId: 0, content: text, commentType: 1 }],
      status: 1, // active
    };
    if (file) {
      const path = file.path.startsWith("/") ? file.path : `/${file.path}`;
      const line = file.line ?? 1;
      body["threadContext"] = {
        filePath: path,
        rightFileStart: { line, offset: 1 },
        rightFileEnd: { line, offset: 1 },
      };
    }
    return this.post<PullRequestThread>(
      this.apis(`git/repositories/${enc(repoId)}/pullrequests/${prId}/threads?api-version=7.1`),
      body,
    );
  }

  async replyToPullRequestThread(
    repoId: string,
    prId: number,
    threadId: number,
    text: string,
  ): Promise<PullRequestComment> {
    return this.post<PullRequestComment>(
      this.apis(
        `git/repositories/${enc(repoId)}/pullrequests/${prId}/threads/${threadId}/comments?api-version=7.1`,
      ),
      { parentCommentId: 1, content: text, commentType: 1 },
    );
  }

  async setPullRequestThreadStatus(
    repoId: string,
    prId: number,
    threadId: number,
    status: string,
  ): Promise<void> {
    await this.patch(
      this.apis(
        `git/repositories/${enc(repoId)}/pullrequests/${prId}/threads/${threadId}?api-version=7.1`,
      ),
      { status },
    );
  }

  /** Changed files, with the two commits to compare them at. */
  async listPullRequestChanges(repoId: string, prId: number): Promise<{ files: PullRequestChange[]; base: string; head: string }> {
    const path = `git/repositories/${enc(repoId)}/pullrequests/${prId}/iterations`;
    const iters = await this.get<{
      value: Array<{ id: number; sourceRefCommit: { commitId: string }; commonRefCommit: { commitId: string } }>;
    }>(this.apis(`${path}?api-version=7.1`));
    const last = iters.value.at(-1);
    if (!last) return { files: [], base: "", head: "" };
    // An iteration is a finished push, so its file list never changes
    const files = await this.cache.getOrFetch(`pr-files:${prId}:${last.id}`, TTL.FIXED, async () => {
      const all: PullRequestChange[] = [];
      let skip: number | undefined = 0;
      do {
        const res: { changeEntries: PullRequestChange[]; nextSkip?: number } = await this.get(
          this.apis(`${path}/${last.id}/changes?$top=2000&$skip=${skip}&api-version=7.1`),
        );
        all.push(...res.changeEntries);
        skip = res.nextSkip;
      } while (skip);
      return all;
    });
    return {
      // A rename also lists the old path as deleted
      files: files.filter((c) => c.item?.path && !c.item.isFolder && !/sourceRename/i.test(c.changeType)),
      base: last.commonRefCommit.commitId,
      head: last.sourceRefCommit.commitId,
    };
  }

  async listPullRequestWorkItems(repoId: string, prId: number): Promise<number[]> {
    const res = await this.get<{ value: Array<{ id: string }> }>(
      this.apis(`git/repositories/${enc(repoId)}/pullrequests/${prId}/workitems?api-version=7.1`),
    );
    return res.value.map((w) => Number(w.id));
  }

  /**
   * File text at a branch or commit, or null when it is binary. Asked for as JSON because
   * Azure DevOps compresses that, and not raw files (5 times faster for a 200 KB file).
   */
  async getFileContent(repoId: string, path: string, ref?: string): Promise<string | null> {
    return this.cache.getOrFetch(`file:${repoId}:${ref ?? ""}:${path}`, ref && isSha(ref) ? TTL.FIXED : TTL.LIVE, async () => {
      const p = new URLSearchParams({
        path, includeContent: "true", includeContentMetadata: "true", $format: "json", "api-version": "7.1", ...version(ref),
      });
      const f = await this.get<{ content?: string; contentMetadata?: { isBinary?: boolean } }>(
        this.apis(`git/repositories/${enc(repoId)}/items?${p}`),
      );
      const text = f.content ?? "";
      // Same test git uses: a NUL near the start means binary
      return f.contentMetadata?.isBinary || text.slice(0, 8000).includes("\0") ? null : text.replace(/^\uFEFF/, "");
    });
  }

  /** Entries under a path. For a file, the one entry is the file itself. */
  async listFiles(
    repoId: string, path: string, ref?: string, recursive = false,
  ): Promise<Array<{ path: string; isFolder?: boolean }>> {
    const p = new URLSearchParams({
      scopePath: path, recursionLevel: recursive ? "full" : "oneLevel", "api-version": "7.1", ...version(ref),
    });
    return (await this.get<{ value: Array<{ path: string; isFolder?: boolean }> }>(
      this.apis(`git/repositories/${enc(repoId)}/items?${p}`),
    )).value;
  }

  // ═══════════════════════════════════════════════════════════════════════════
  // PIPELINES & BUILDS
  // ═══════════════════════════════════════════════════════════════════════════

  async listPipelines(): Promise<Pipeline[]> {
    const res = await this.get<{ value: Pipeline[] }>(
      this.apis("pipelines?api-version=7.1"),
    );
    return res.value;
  }

  async listBuilds(
    opts: {
      pipelineId?: number;
      branch?: string;
      status?: "all" | "inProgress" | "completed" | "cancelling" | "notStarted";
      result?: "succeeded" | "failed" | "canceled" | "partiallySucceeded";
      top?: number;
    } = {},
  ): Promise<Build[]> {
    const p = new URLSearchParams({ "api-version": "7.1" });
    if (opts.pipelineId) p.set("definitions", String(opts.pipelineId));
    if (opts.branch) p.set("branchName", opts.branch);
    if (opts.status) p.set("statusFilter", opts.status);
    if (opts.result) p.set("resultFilter", opts.result);
    if (opts.top) p.set("$top", String(opts.top));

    const res = await this.get<{ value: Build[] }>(
      this.apis(`build/builds?${p.toString()}`),
    );
    return res.value;
  }

  async getBuild(buildId: number): Promise<Build> {
    return this.get<Build>(
      this.apis(`build/builds/${buildId}?api-version=7.1`),
    );
  }

  async getBuildTimeline(buildId: number): Promise<BuildTimeline> {
    return this.get<BuildTimeline>(
      this.apis(`build/builds/${buildId}/timeline?api-version=7.1`),
    );
  }

  async getBuildLogs(buildId: number): Promise<BuildLog[]> {
    const res = await this.get<{ value: BuildLog[] }>(
      this.apis(`build/builds/${buildId}/logs?api-version=7.1`),
    );
    return res.value;
  }

  async getBuildLogContent(buildId: number, logId: number): Promise<string> {
    const res = await this.request(
      this.apis(`build/builds/${buildId}/logs/${logId}?api-version=7.1`),
      {
        headers: { ...this.headers, Accept: "text/plain" },
      },
    );
    if (!res.ok) throw new Error(`GET build log → ${res.status}`);
    return res.text();
  }

  async queueBuild(
    pipelineId: number,
    branch?: string,
    variables?: Record<string, string>,
  ): Promise<Build> {
    const body: Record<string, unknown> = { definition: { id: pipelineId } };
    if (branch) body["sourceBranch"] = branch;
    if (variables) body["parameters"] = JSON.stringify(variables);
    return this.post<Build>(this.apis("build/builds?api-version=7.1"), body);
  }

  async cancelBuild(buildId: number): Promise<void> {
    await this.patch(this.apis(`build/builds/${buildId}?api-version=7.1`), {
      status: "cancelling",
    });
  }

  // ═══════════════════════════════════════════════════════════════════════════
  // RELEASES
  // ═══════════════════════════════════════════════════════════════════════════

  async listReleaseDefinitions(): Promise<ReleaseDefinition[]> {
    const res = await this.get<{ value: ReleaseDefinition[] }>(
      this.rmapis("release/definitions?$expand=environments&api-version=7.1"),
    );
    return res.value;
  }

  async getReleaseDefinition(id: number): Promise<ReleaseDefinition> {
    return this.get<ReleaseDefinition>(
      this.rmapis(`release/definitions/${id}?api-version=7.1`),
    );
  }

  async listReleases(
    opts: {
      definitionId?: number;
      status?: "draft" | "active" | "abandoned";
      top?: number;
    } = {},
  ): Promise<Release[]> {
    const p = new URLSearchParams({
      "api-version": "7.1",
      $expand: "environments",
    });
    if (opts.definitionId) p.set("definitionId", String(opts.definitionId));
    if (opts.status) p.set("statusFilter", opts.status);
    if (opts.top) p.set("$top", String(opts.top));

    const res = await this.get<{ value: Release[] }>(
      this.rmapis(`release/releases?${p.toString()}`),
    );
    return res.value;
  }

  async getRelease(releaseId: number): Promise<Release> {
    return this.get<Release>(
      this.rmapis(`release/releases/${releaseId}?api-version=7.1`),
    );
  }

  async createRelease(
    definitionId: number,
    description?: string,
    artifacts?: Array<{
      alias: string;
      instanceReference: { id: string; name: string };
    }>,
  ): Promise<Release> {
    return this.post<Release>(this.rmapis("release/releases?api-version=7.1"), {
      definitionId,
      description: description ?? "",
      artifacts: artifacts ?? [],
      isDraft: false,
      reason: "manual",
      manualEnvironments: [],
    });
  }
}
