// ─── Auth management ─────────────────────────────────────────────────────────
// PAT: ask org + PAT, validate, list projects → user picks
// OAuth: browser auth-code + PKCE, list orgs → user picks org, list projects → user picks
//        One sign-in covers Azure DevOps and Teams: the refresh token is not tied to a
//        resource, so it is exchanged for a DevOps token and a Microsoft Graph token.
// Token stored at ~/.azure-mcp-auth.json (mode 0600)

import { readFile, writeFile, unlink, rename } from "node:fs/promises";
import { createServer } from "node:http";
import type { AddressInfo } from "node:net";
import { spawn } from "node:child_process";
import { randomBytes, createHash } from "node:crypto";
import { homedir, release } from "node:os";
import { join } from "node:path";
import * as readline from "node:readline/promises";
import { send } from "./http.ts";

const authFile = () => join(process.env["HOME"] ?? homedir(), ".azure-mcp-auth.json");

// Bundled Azure AD app — registered by the azure-board-mcp project.
// Multitenant public client: any Azure AD work account can sign in.
// No secret needed — safe to ship in the binary.
// Users can override with AZURE_CLIENT_ID + AZURE_TENANT_ID to use their own app.
const BUNDLED_CLIENT_ID = "e2ba32e7-6d24-4919-ba7b-37199c495247";
const BUNDLED_TENANT_ID = "organizations"; // accepts any Azure AD tenant

const ADO_RESOURCE = "499b84ac-1321-427f-aa17-267ca6975798";
// .default requests all delegated permissions the app has been granted on this resource.
// More reliable than listing specific vso.* scopes — Azure accepts it as long as the app
// has any Azure DevOps permission (user_impersonation) in its registration.
const ADO_SCOPE = `${ADO_RESOURCE}/.default`;
// Same idea for Graph: whatever is assigned to the app in the portal is what I get.
const GRAPH_SCOPE = "https://graph.microsoft.com/.default";

/** Graph permissions the Teams tools use. Any one name in a row satisfies that row. */
const TEAMS_READ_SCOPES = [
  ["User.Read", "User.Read.All", "User.ReadWrite"],
  ["User.ReadBasic.All", "User.Read.All", "Directory.Read.All"],
  ["Team.ReadBasic.All", "TeamSettings.Read.All", "TeamSettings.ReadWrite.All"],
  ["Channel.ReadBasic.All", "ChannelSettings.Read.All", "ChannelSettings.ReadWrite.All"],
  ["ChannelMessage.Read.All"],
  ["TeamMember.Read.All", "TeamMember.ReadWrite.All"],
  ["Chat.Read", "Chat.ReadWrite"],
];
const TEAMS_WRITE_SCOPES = [
  ["ChannelMessage.Send"],
  ["ChannelMessage.ReadWrite"],
  ["Chat.ReadWrite"],
  ["Files.ReadWrite.All"],
];

/** Permissions the Teams tools need that were not granted. */
export function missingTeamsScopes(granted: string[], readOnly = false): string[] {
  const have = new Set(granted.map((s) => s.toLowerCase()));
  return [...TEAMS_READ_SCOPES, ...(readOnly ? [] : TEAMS_WRITE_SCOPES)]
    .filter((names) => !names.some((n) => have.has(n.toLowerCase())))
    .map((names) => names[0]!);
}

/** True once at least one chat or channel message permission is granted. */
const hasTeamsAccess = (granted: string[]) =>
  granted.some((s) => /^(Chat|ChannelMessage)\./i.test(s));

// ═════════════════════════════════════════════════════════════════════════════

export interface StoredAuth {
  type: "pat" | "oauth";
  org: string;
  project?: string;   // set on first use via switch_project tool
  token: string;
  expiresAt?: number;
  displayName?: string;
  // OAuth only
  signInId?: string;        // tells this sign-in apart from a later one in the same file
  refreshToken?: string;
  clientId?: string;
  tenantId?: string;
  readOnly?: boolean;       // signed in with --read-only: Teams write tools stay hidden
  teamsScopes?: string[];   // Graph permissions granted at sign-in; absent = Teams is off
  graph?: { token: string; expiresAt: number }; // shared so a new session skips a renewal
}

// ── Load ──────────────────────────────────────────────────────────────────────

function envAuth(): StoredAuth | null {
  if (process.env["AZURE_PAT"] && process.env["AZURE_ORG"] && process.env["AZURE_PROJECT"]) {
    return {
      type: "pat",
      org: process.env["AZURE_ORG"],
      project: process.env["AZURE_PROJECT"],
      token: process.env["AZURE_PAT"],
    };
  }
  if (process.env["AUTH_TOKEN"] && process.env["AZURE_ORG"] && process.env["AZURE_PROJECT"]) {
    return {
      type: "oauth",
      org: process.env["AZURE_ORG"],
      project: process.env["AZURE_PROJECT"],
      token: process.env["AUTH_TOKEN"],
    };
  }
  return null;
}

async function readStored(): Promise<StoredAuth | null> {
  try {
    return JSON.parse(await readFile(authFile(), "utf8")) as StoredAuth;
  } catch {
    return null;
  }
}

export async function loadAuth(): Promise<StoredAuth | null> {
  return envAuth() ?? (await readStored());
}

async function save(auth: StoredAuth): Promise<void> {
  // Write then rename: several MCP processes share this file, none should read half of it
  const tmp = `${authFile()}.${process.pid}.tmp`;
  await writeFile(tmp, JSON.stringify(auth, null, 2), { mode: 0o600 });
  await rename(tmp, authFile());
}

// ── Tokens ────────────────────────────────────────────────────────────────────

interface TokenResponse {
  access_token: string;
  expires_in: number;
  refresh_token?: string;
  scope?: string;
}

export class AuthError extends Error {}

async function requestToken(tenantId: string, params: Record<string, string>): Promise<TokenResponse> {
  const res = await send(`https://login.microsoftonline.com/${tenantId}/oauth2/v2.0/token`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams(params).toString(),
  }, true);
  if (!res.ok) {
    const err = (await res.json().catch(() => ({}))) as { error?: string; error_description?: string };
    throw new AuthError(`${err.error ?? "unknown_error"}: ${err.error_description ?? res.statusText}`);
  }
  return (await res.json()) as TokenResponse;
}

/** "https://graph.microsoft.com/Chat.Read openid" → ["Chat.Read", "openid"] */
const parseScopes = (scope = "") =>
  scope.split(/\s+/).filter(Boolean).map((s) => s.replace(/^https:\/\/graph\.microsoft\.com\//i, ""));

const EXPIRY_MARGIN_MS = 5 * 60_000;
const REAUTH = "Call the sign_in tool, or run: npx azure-board-mcp authenticate";

/**
 * Credentials for a running server. DevOps uses env vars when set, otherwise the stored
 * sign-in. Teams always uses the stored sign-in, since Graph does not accept a PAT.
 */
export class AuthSession {
  /** Called when another process signed in and this one took it over. */
  onSwitch?: () => void;
  private writes: Promise<void> = Promise.resolve(); // one file write at a time
  private pending = new Map<string, Promise<TokenResponse>>();

  constructor(
    private env: StoredAuth | null,
    private signIn: StoredAuth | null,
  ) {}

  /** Always returns a session. One without credentials can still run the sign_in tool. */
  static async load(): Promise<AuthSession> {
    return new AuthSession(envAuth(), await readStored());
  }

  /** Pick up a sign-in that was just saved, without restarting the server. */
  async reload(): Promise<void> {
    this.signIn = await readStored();
  }

  /**
   * Take over what another process saved since: a renewed token, or a new sign-in from
   * `authenticate` in a terminal, which used to need an editor restart to be noticed.
   */
  async sync(): Promise<void> {
    const stored = await readStored();
    if (!stored) return;
    const mine = this.signIn;
    const same = mine && mine.signInId === stored.signInId && mine.type === stored.type && mine.org === stored.org
      && (mine.type === "oauth" || mine.token === stored.token);
    // The project is a choice of this session, so another one switching must not move it
    this.signIn = same ? { ...stored, project: mine.project } : stored;
    if (!same) this.onSwitch?.();
  }

  get signedIn(): boolean { return Boolean(this.env ?? this.signIn); }
  get fromEnv(): boolean { return Boolean(this.env); }
  get ado(): StoredAuth {
    const auth = this.env ?? this.signIn;
    if (!auth) throw new AuthError(`Not signed in. ${REAUTH}`);
    return auth;
  }

  get readOnly(): boolean { return this.signIn?.readOnly ?? false; }
  get teamsScopes(): string[] { return this.signIn?.teamsScopes ?? []; }
  get teamsEnabled(): boolean {
    return this.signIn?.type === "oauth" && Boolean(this.signIn.refreshToken) && hasTeamsAccess(this.teamsScopes);
  }

  private get canRefreshAdo(): boolean {
    return !this.env && Boolean(this.signIn?.refreshToken);
  }

  /** Authorization header for Azure DevOps, refreshed when it is about to expire. */
  async adoHeader(force = false): Promise<string> {
    const stale = () => (this.ado.expiresAt ?? Infinity) - EXPIRY_MARGIN_MS < Date.now();
    if (this.canRefreshAdo && !force && stale()) await this.sync();
    if (this.canRefreshAdo && (force || stale())) {
      const t = await this.refresh(ADO_SCOPE);
      this.ado.token = t.access_token;
      this.ado.expiresAt = Date.now() + t.expires_in * 1000;
      // A failed write only costs an extra renewal next start
      await this.persist({ token: this.ado.token, expiresAt: this.ado.expiresAt }).catch(() => {});
    }
    return buildAuthHeader(this.ado);
  }

  /** A different header to try after `rejected` got a 401, or undefined when there is none. */
  async renewAdo(rejected: string): Promise<string | undefined> {
    if (this.env) return undefined;
    if (buildAuthHeader(this.ado) === rejected) await this.sync();
    const now = buildAuthHeader(this.ado);
    if (now !== rejected) return now;
    return this.canRefreshAdo ? this.adoHeader(true) : undefined;
  }

  /** Microsoft Graph access token, minted from the same sign-in. */
  async graphToken(force = false): Promise<string> {
    if (!this.signIn?.refreshToken) {
      throw new AuthError(`Teams needs the browser sign-in (a PAT only covers Azure DevOps). ${REAUTH}`);
    }
    const good = () => (this.signIn?.graph?.expiresAt ?? 0) - EXPIRY_MARGIN_MS > Date.now();
    if (!force && !good()) await this.sync();
    if (force || !good()) {
      const t = await this.refresh(GRAPH_SCOPE);
      const graph = { token: t.access_token, expiresAt: Date.now() + t.expires_in * 1000 };
      this.signIn!.graph = graph;
      await this.persist({ graph }).catch(() => {});
    }
    return this.signIn!.graph!.token;
  }

  async setProject(project: string): Promise<void> {
    this.ado.project = project;
    // Env credentials win on every start, so there is nothing to persist for them, and
    // writing them out would replace the stored sign-in that Teams depends on.
    if (this.env) return;
    await this.persist({ project });
  }

  /** Concurrent callers share one refresh per resource. */
  private refresh(scope: string): Promise<TokenResponse> {
    const running = this.pending.get(scope);
    if (running) return running;
    const p = this.doRefresh(scope).finally(() => this.pending.delete(scope));
    this.pending.set(scope, p);
    return p;
  }

  private async doRefresh(scope: string, again = true): Promise<TokenResponse> {
    const auth = this.signIn!;
    try {
      const t = await requestToken(auth.tenantId ?? BUNDLED_TENANT_ID, {
        client_id: auth.clientId ?? BUNDLED_CLIENT_ID,
        grant_type: "refresh_token",
        refresh_token: auth.refreshToken!,
        scope: `${scope} offline_access`,
      });
      if (t.refresh_token) {
        auth.refreshToken = t.refresh_token;
        await this.persist({ refreshToken: t.refresh_token }).catch(() => {});
      }
      return t;
    } catch (e) {
      if (e instanceof AuthError && again) {
        await this.sync();
        if (this.signIn?.refreshToken && this.signIn.signInId !== auth.signInId) return this.doRefresh(scope, false);
      }
      if (e instanceof AuthError) throw new AuthError(`Sign-in could not be renewed. ${REAUTH}\n${e.message}`);
      throw e;
    }
  }

  /** Merge into the file on disk so another process's project switch is not lost. */
  private persist(patch: Partial<StoredAuth>): Promise<void> {
    const write = this.writes.then(async () => {
      const current = await readStored();
      const mine = this.signIn;
      // Signed out, or signed in again, while this process was running: leave that alone
      if (!current || !mine || current.type !== mine.type || current.signInId !== mine.signInId) return;
      await save({ ...current, ...patch });
    });
    this.writes = write.catch(() => {});
    return write;
  }
}

// ── CLI commands ──────────────────────────────────────────────────────────────

export async function cmdLogout(): Promise<void> {
  try {
    await unlink(authFile());
    console.log(`Logged out (removed ${authFile()})`);
  } catch {
    console.log("No stored credentials found.");
  }
}

export async function cmdCheck(): Promise<void> {
  const session = await AuthSession.load();
  if (!session.signedIn) {
    console.log("Not authenticated.\nRun: npx azure-board-mcp authenticate");
    return;
  }
  const auth = session.ado;
  let header: string;
  try {
    header = await session.adoHeader();
  } catch (e) {
    console.log(`\n  ✗ ${e instanceof Error ? e.message : e}`);
    return;
  }

  console.log("\nAuthentication Status");
  console.log("─────────────────────");
  console.log(`  Type:    ${auth.type.toUpperCase()}`);
  console.log(`  Org:     ${auth.org}`);
  console.log(`  Project: ${auth.project}`);
  if (auth.displayName) console.log(`  User:    ${auth.displayName}`);
  if (auth.expiresAt) {
    const expired = auth.expiresAt < Date.now();
    const dt = new Date(auth.expiresAt).toISOString().slice(0, 16);
    console.log(`  Expires: ${dt}${expired ? " (EXPIRED)" : ""}`);
  }

  // connectionData accepts org-scoped PATs, which the profile endpoint rejects
  const res = await fetch(`https://dev.azure.com/${auth.org}/_apis/connectionData`, {
    headers: { Authorization: header, Accept: "application/json" },
  });
  if (res.ok && res.status !== 203) {
    const c = (await res.json()) as { authenticatedUser?: { providerDisplayName?: string } };
    console.log(`\n  ✓ Azure DevOps: ${c.authenticatedUser?.providerDisplayName ?? "ok"}`);
  } else {
    console.log(`\n  ✗ Azure DevOps rejected the credentials (${res.status}). Run: npx azure-board-mcp authenticate`);
  }

  if (!session.teamsEnabled) {
    console.log("  – Teams off: sign in with `authenticate` (browser) to turn it on");
    return;
  }
  try {
    await session.graphToken();
    console.log("  ✓ Teams connected through the same sign-in");
    printMissingScopes(session.teamsScopes, session.readOnly);
  } catch (e) {
    console.log(`  ✗ Teams: ${e instanceof Error ? e.message : e}`);
  }
}

function printMissingScopes(granted: string[], readOnly: boolean, log: (l: string) => void = console.log): void {
  const missing = missingTeamsScopes(granted, readOnly);
  if (missing.length) log(`    Not granted, so some Teams tools will fail: ${missing.join(", ")}`);
}

export async function cmdAuthenticate(opts: {
  pat?: boolean;
  readOnly?: boolean;
  clientId?: string;
  tenantId?: string;
  teams?: boolean;
  deviceCode?: boolean;
}): Promise<void> {
  if (opts.pat) {
    await flowPat();
  } else {
    try {
      await signIn(opts, { interactive: true, log: (l) => console.log(l), chooseOrg: (orgs) => pickFromList("Organization", orgs) });
    } catch (e) {
      console.error(`\n${e instanceof Error ? e.message : e}`);
      process.exit(1);
    }
  }
}

// ── PAT flow ──────────────────────────────────────────────────────────────────

async function flowPat(): Promise<void> {
  const rl = readline.createInterface({ input: process.stdin, output: process.stdout });

  console.log("\nAzure DevOps Authentication (PAT)");
  console.log("──────────────────────────────────");
  console.log("Required scopes: Work Items (Read & Write)  ·  Build (Read)  ·  Code (Read)\n");

  const org = (await rl.question("Organization name: ")).trim();
  if (!org) { console.error("Organization is required."); process.exit(1); }

  // Open the browser to the exact token creation page for this org
  const tokenUrl = `https://dev.azure.com/${org}/_usersSettings/tokens`;
  console.log(`\nOpening token page: ${tokenUrl}`);
  openBrowser(tokenUrl);

  const pat = (await rl.question("\nPaste PAT token:   ")).trim();
  rl.close();

  if (!pat) { console.error("PAT is required."); process.exit(1); }

  process.stdout.write("\nValidating… ");
  const b64 = Buffer.from(`:${pat}`).toString("base64");
  const headers = { Authorization: `Basic ${b64}`, Accept: "application/json" };

  // Validate against the org endpoint — works for both org-scoped and all-orgs PATs
  const connRes = await fetch(
    `https://dev.azure.com/${org}/_apis/connectionData?api-version=7.1`,
    { headers },
  );
  if (!connRes.ok) {
    process.stdout.write("failed.\n");
    console.error(`HTTP ${connRes.status} — PAT may be expired, wrong org, or missing scopes.`);
    console.error(`Verify at: ${tokenUrl}`);
    process.exit(1);
  }
  const conn = (await connRes.json()) as { authenticatedUser?: { providerDisplayName?: string; subjectDescriptor?: string } };
  const displayName = conn.authenticatedUser?.providerDisplayName ?? "unknown";
  process.stdout.write("ok.\n");
  console.log(`\nAuthenticated as ${displayName}\n`);

  await save({ type: "pat", org, token: pat, displayName });

  console.log(`\n✓  Saved  —  ${org}`);
  console.log(`   No project selected yet — the AI will ask you when the MCP starts.`);
  console.log(`   Stored at ${authFile()}\n`);
}

// ── OAuth browser flow (pure fetch — no MSAL) ────────────────────────────────

function generatePkce(): { verifier: string; challenge: string } {
  const verifier = randomBytes(32).toString("base64url");
  const challenge = createHash("sha256").update(verifier).digest("base64url");
  return { verifier, challenge };
}

export interface SignInIO {
  /** true when stdin is a terminal. In the MCP server stdin carries the protocol. */
  interactive: boolean;
  log(line: string): void;
  chooseOrg(orgs: string[]): Promise<string>;
}

export interface SignInOptions {
  readOnly?: boolean;
  clientId?: string;
  tenantId?: string;
  teams?: boolean;
  org?: string;
  deviceCode?: boolean; // for machines without a browser
}

/** One browser round trip: open the sign-in page, wait for the code, swap it for tokens. */
async function browserSignIn(opts: {
  clientId: string;
  tenantId: string;
  scope: string;
  extra?: Record<string, string>;
}, io: SignInIO): Promise<TokenResponse> {
  const { clientId, tenantId } = opts;
  const scope = `${opts.scope} offline_access`;
  const port = await findFreePort();
  const redirectUri = `http://localhost:${port}`;

  const { verifier, challenge } = generatePkce();
  const state = randomBytes(16).toString("hex");

  // Build authorization URL — encode scope with %20 (not +) to avoid any
  // Azure parser edge cases with plus-encoded spaces in the scope value.
  const authParams = new URLSearchParams({
    client_id: clientId,
    response_type: "code",
    redirect_uri: redirectUri,
    response_mode: "query",
    code_challenge: challenge,
    code_challenge_method: "S256",
    state,
    ...opts.extra,
  });
  const authUrl =
    `https://login.microsoftonline.com/${tenantId}/oauth2/v2.0/authorize` +
    `?${authParams}&scope=${encodeURIComponent(scope)}`;

  io.log(`If it doesn't open, copy this whole link into a browser on this machine:\n\n  ${authUrl}\n`);
  const code = await waitForAuthCode(port, state, authUrl, io);

  // Exchange code for token with a plain POST — no MSAL, no client_secret needed
  return requestToken(tenantId, {
    client_id: clientId,
    grant_type: "authorization_code",
    code,
    redirect_uri: redirectUri,
    code_verifier: verifier,
    scope,
  });
}

/** Sign in from any other device by typing a short code. Needs no browser or localhost here. */
async function deviceSignIn(opts: { clientId: string; tenantId: string; scope: string }, io: SignInIO): Promise<TokenResponse> {
  const res = await fetch(`https://login.microsoftonline.com/${opts.tenantId}/oauth2/v2.0/devicecode`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({ client_id: opts.clientId, scope: `${opts.scope} offline_access` }).toString(),
  });
  const d = (await res.json()) as {
    device_code: string; user_code: string; verification_uri: string; expires_in: number; interval?: number;
    error?: string; error_description?: string;
  };
  if (!res.ok) throw new AuthError(`${d.error}: ${d.error_description}`);
  io.log(`On any device, open ${d.verification_uri} and enter the code ${d.user_code}`);

  let wait = (d.interval ?? 5) * 1000;
  const deadline = Date.now() + d.expires_in * 1000;
  while (Date.now() < deadline) {
    await new Promise((r) => setTimeout(r, wait));
    try {
      return await requestToken(opts.tenantId, {
        client_id: opts.clientId,
        grant_type: "urn:ietf:params:oauth:grant-type:device_code",
        device_code: d.device_code,
      });
    } catch (e) {
      const msg = e instanceof AuthError ? e.message : "";
      if (msg.startsWith("slow_down")) wait += 5000;
      else if (!msg.startsWith("authorization_pending")) throw e;
    }
  }
  throw new AuthError("The code expired before anyone entered it. Try again.");
}

/** Browser sign-in for Azure DevOps and Teams. Saves the result. */
export async function signIn(opts: SignInOptions, io: SignInIO): Promise<void> {
  // Priority: CLI flag → env var → bundled default
  const clientId = opts.clientId ?? process.env["AZURE_CLIENT_ID"] ?? BUNDLED_CLIENT_ID;
  const tenantId = opts.tenantId ?? process.env["AZURE_TENANT_ID"] ?? BUNDLED_TENANT_ID;

  if (opts.clientId || opts.tenantId) {
    io.log(`Using custom app: client=${clientId} tenant=${tenantId}`);
  }

  if (!opts.deviceCode) io.log("\nOpening browser for Microsoft sign-in…");
  const tokenData = await (opts.deviceCode ? deviceSignIn : browserSignIn)({ clientId, tenantId, scope: ADO_SCOPE }, io);

  const accessToken = tokenData.access_token;
  const expiresAt = Date.now() + tokenData.expires_in * 1000;

  // Extract display name from JWT payload
  let displayName = "(unknown)";
  let upn: string | undefined;
  try {
    const payload = JSON.parse(Buffer.from(accessToken.split(".")[1]!, "base64url").toString()) as {
      name?: string; upn?: string; unique_name?: string;
    };
    upn = payload.upn ?? payload.unique_name;
    displayName = payload.name ?? payload.upn ?? payload.unique_name ?? "(unknown)";
  } catch { /* ignore */ }

  io.log(`\nSigned in as ${displayName}\n`);

  const bearerHeaders = { Authorization: `Bearer ${accessToken}`, Accept: "application/json" };

  const org = opts.org ?? (await findOrg(bearerHeaders, io));
  const previous = await loadAuth();

  const auth: StoredAuth = {
    type: "oauth", org, token: accessToken, expiresAt, displayName,
    project: previous?.org === org ? previous.project : undefined,
    signInId: randomBytes(8).toString("hex"),
    refreshToken: tokenData.refresh_token, clientId, tenantId, readOnly: opts.readOnly,
  };
  await save(auth); // DevOps is usable from here on, whatever happens with Teams

  io.log(`\n✓  Saved  —  ${org}`);
  if (opts.teams !== false) await connectTeams(auth, io, opts.deviceCode ?? false, upn);
}

async function findOrg(headers: Record<string, string>, io: SignInIO): Promise<string> {
  const get = async <T>(url: string): Promise<T | undefined> => {
    const res = await fetch(url, { headers });
    return res.ok && res.status !== 203 ? ((await res.json()) as T) : undefined;
  };
  const profile = await get<{ publicAlias: string }>(
    "https://app.vssps.visualstudio.com/_apis/profile/profiles/me?api-version=7.1",
  );
  const accounts = profile && await get<{ value: Array<{ accountName: string }> }>(
    `https://app.vssps.visualstudio.com/_apis/accounts?memberId=${profile.publicAlias}&api-version=7.1`,
  );
  const orgs = accounts?.value.map((a) => a.accountName) ?? [];
  if (orgs.length === 1) return orgs[0]!;
  if (orgs.length) return io.chooseOrg(orgs);
  if (!io.interactive) throw new Error("Could not find your Azure DevOps organization. Pass its name as org.");
  const rl = readline.createInterface({ input: process.stdin, output: process.stdout });
  const typed = (await rl.question("Organization name: ")).trim();
  rl.close();
  if (!typed) throw new Error("Organization is required.");
  return typed;
}

/** Turn on Teams for a fresh sign-in. Never throws: DevOps must keep working without it. */
async function connectTeams(auth: StoredAuth, io: SignInIO, deviceCode: boolean, upn?: string): Promise<void> {
  const app = { clientId: auth.clientId!, tenantId: auth.tenantId! };
  let granted: string[] = [];
  let reason = "";

  // Usual case: the first sign-in already covered every permission assigned to the app
  try {
    if (auth.refreshToken) {
      const t = await requestToken(app.tenantId, {
        client_id: app.clientId,
        grant_type: "refresh_token",
        refresh_token: auth.refreshToken,
        scope: `${GRAPH_SCOPE} offline_access`,
      });
      granted = parseScopes(t.scope);
      auth.refreshToken = t.refresh_token ?? auth.refreshToken;
    }
  } catch (e) { reason = e instanceof Error ? e.message : String(e); }

  // The account approved this app before Teams permissions were assigned, so ask once more
  if (!hasTeamsAccess(granted)) {
    io.log("\nTeams permissions need approval. One more sign-in step…");
    io.log("(Ctrl+C to skip. Azure DevOps is already set up.)");
    try {
      const t = await (deviceCode ? deviceSignIn : browserSignIn)({
        ...app,
        scope: GRAPH_SCOPE,
        extra: { prompt: "consent", ...(upn ? { login_hint: upn } : {}) },
      }, io);
      granted = parseScopes(t.scope);
      auth.refreshToken = t.refresh_token ?? auth.refreshToken;
    } catch (e) { reason = e instanceof Error ? e.message : String(e); }
  }

  if (!hasTeamsAccess(granted)) {
    io.log(`\n✗  Teams not connected. Azure DevOps works as usual.`);
    if (reason) io.log(`   ${reason}`);
    io.log(`   App ${app.clientId} needs these delegated Microsoft Graph permissions, with admin consent:`);
    io.log(`   ${missingTeamsScopes(granted, auth.readOnly).join(", ")}`);
    return;
  }

  auth.teamsScopes = granted;
  await save(auth);
  io.log(`✓  Teams connected through the same sign-in`);
  printMissingScopes(granted, auth.readOnly ?? false, io.log);
}

// ── Shared helpers ────────────────────────────────────────────────────────────

/** Fetch the project list for an org and let the user pick one. */
async function pickProject(org: string, headers: Record<string, string>): Promise<string> {
  process.stdout.write(`Fetching projects for "${org}"… `);
  const res = await fetch(
    `https://dev.azure.com/${org}/_apis/projects?$top=200&api-version=7.1`,
    { headers },
  );
  if (!res.ok) {
    process.stdout.write("failed.\n");
    console.error(`Could not list projects: HTTP ${res.status}`);
    // Fall back to manual entry
    const rl = readline.createInterface({ input: process.stdin, output: process.stdout });
    const proj = (await rl.question("Project name: ")).trim();
    rl.close();
    return proj;
  }
  const data = (await res.json()) as { value: Array<{ name: string }> };
  process.stdout.write("ok.\n");
  return pickFromList("Project", data.value.map((p) => p.name));
}

/** Print a numbered list and return the chosen item. Auto-selects if only one. */
async function pickFromList(label: string, items: string[]): Promise<string> {
  if (items.length === 0) {
    console.error(`No ${label.toLowerCase()}s found.`);
    process.exit(1);
  }
  if (items.length === 1) {
    console.log(`${label}: ${items[0]} (only one found, auto-selected)`);
    return items[0]!;
  }

  console.log(`\n${label}s:`);
  items.forEach((item, i) => console.log(`  ${i + 1}. ${item}`));

  const rl = readline.createInterface({ input: process.stdin, output: process.stdout });
  let chosen: string | undefined;
  while (!chosen) {
    const answer = (await rl.question(`\nChoose ${label} (1-${items.length}): `)).trim();
    const n = parseInt(answer, 10);
    if (n >= 1 && n <= items.length) chosen = items[n - 1];
    else console.log(`  Please enter a number between 1 and ${items.length}.`);
  }
  rl.close();
  return chosen;
}

/** Find a free TCP port by binding to :0. */
function findFreePort(): Promise<number> {
  return new Promise((resolve, reject) => {
    const srv = createServer();
    srv.listen(0, "127.0.0.1", () => {
      const port = (srv.address() as AddressInfo).port;
      srv.close(() => resolve(port));
    });
    srv.on("error", reject);
  });
}

/** Spin up a one-shot HTTP server, wait for the OAuth callback, return the auth code.
 *  Falls back to manual URL paste after 20 s — handles corporate proxies that block
 *  browser→localhost redirects. */
function waitForAuthCode(port: number, expectedState: string): Promise<string> {
  return new Promise((resolve, reject) => {
    let settled = false;

    const done = (code: string) => {
      if (settled) return;
      settled = true;
      clearTimeout(hintTimer);
      clearTimeout(hardTimeout);
      srv.close(() => {});
      resolve(code);
    };

    const fail = (err: Error) => {
      if (settled) return;
      settled = true;
      clearTimeout(hintTimer);
      clearTimeout(hardTimeout);
      srv.close(() => {});
      reject(err);
    };

    const htmlPage = (msg: string, ok: boolean) =>
      `<html><head><title>Azure DevOps MCP</title></head><body style="font-family:sans-serif;padding:40px">` +
      `<h2 style="color:${ok ? "#107c10" : "#a80000"}">${msg}</h2>` +
      `<p>You can close this tab and return to the terminal.</p></body></html>`;

    const srv = createServer((req, res) => {
      const url = new URL(req.url ?? "/", `http://localhost:${port}`);
      const code = url.searchParams.get("code");
      const state = url.searchParams.get("state");
      const error = url.searchParams.get("error");

      if (code && state === expectedState) {
        res.writeHead(200, { "Content-Type": "text/html" });
        res.end(htmlPage("Authentication successful! You can close this tab.", true));
        done(code);
      } else if (error) {
        res.writeHead(400, { "Content-Type": "text/html" });
        res.end(htmlPage(`Authentication failed: ${error}`, false));
        fail(new Error(`Auth error from Azure: ${error}`));
      } else {
        res.writeHead(400, { "Content-Type": "text/html" });
        res.end(htmlPage("Unexpected request.", false));
      }
    });
    srv.listen(port, "127.0.0.1");
    srv.on("error", fail);

    // After 20 s with no redirect (e.g. corporate proxy blocks localhost),
    // prompt the user to paste the redirect URL from the browser's address bar.
    const hintTimer = setTimeout(async () => {
      if (settled) return;
      process.stderr.write(
        "\n──────────────────────────────────────────────────────────\n" +
        "Browser didn't redirect automatically?\n" +
        "  1. Look at your browser's address bar — it may show a URL\n" +
        "     starting with  http://localhost:" + port + "/?code=...\n" +
        "  2. Copy that full URL and paste it below.\n" +
        "  3. Still signing in? Just wait — this prompt stays open.\n" +
        "──────────────────────────────────────────────────────────\n\n",
      );

      const rl = readline.createInterface({ input: process.stdin, output: process.stdout });
      try {
        const pasted = (await rl.question("Paste redirect URL (or wait for auto-redirect): ")).trim();
        rl.close();
        if (settled || !pasted) return; // user pressed Enter with nothing — keep waiting

        let parsed: URL;
        try { parsed = new URL(pasted); }
        catch { return fail(new Error("Invalid URL pasted — could not parse.")); }

        const code = parsed.searchParams.get("code");
        const state = parsed.searchParams.get("state");
        const error = parsed.searchParams.get("error");

        if (error) return fail(new Error(`Auth error in redirect: ${error}`));
        if (!code) return fail(new Error("No 'code' found in the pasted URL. Make sure you copied the full browser address."));
        if (state !== expectedState) return fail(new Error("State mismatch in pasted URL — try authenticating again."));
        done(code);
      } catch (e) {
        rl.close();
        if (!settled) fail(e instanceof Error ? e : new Error(String(e)));
      }
    }, 20_000);

    // Hard 5-minute total timeout
    const hardTimeout = setTimeout(() => {
      fail(new Error("OAuth timeout: no response after 5 minutes. Try again."));
    }, 5 * 60_000);
  });
}

/** Open a URL in the system browser (macOS / Windows / Linux). */
function openBrowser(url: string): void {
  const cmd =
    process.platform === "darwin" ? "open" :
    process.platform === "win32" ? "cmd" :
    "xdg-open";
  const args = process.platform === "win32" ? ["/c", "start", url] : [url];
  spawn(cmd, args, { detached: true, stdio: "ignore" }).unref();
}

// ── Helpers ───────────────────────────────────────────────────────────────────

export function buildAuthHeader(auth: StoredAuth): string {
  return auth.type === "oauth"
    ? `Bearer ${auth.token}`
    : `Basic ${Buffer.from(`:${auth.token}`).toString("base64")}`;
}
