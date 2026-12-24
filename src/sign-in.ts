// ─── sign_in tool ────────────────────────────────────────────────────────────
// Lets an agent start the browser sign-in without a terminal. MCP clients give up on a
// call after about a minute, so the flow runs in the background and the tool reports on it.

import { signIn, type AuthSession, type SignInOptions } from "./auth.ts";

const WAIT_MS = 45_000;

export class SignInFlow {
  private state: "idle" | "running" | "finished" = "idle"; // finished = result not reported yet
  private log: string[] = [];
  private orgs?: { names: string[]; choose: (org: string) => void };
  private error?: string;

  constructor(
    private readonly session: AuthSession,
    private readonly onChange: () => void,
    private readonly run: typeof signIn = signIn,
    private readonly waitMs = WAIT_MS,
  ) {}

  /** Start, or check on, the sign-in. Returns text for the agent. */
  async step(opts: SignInOptions): Promise<{ text: string; failed: boolean }> {
    if (this.orgs && opts.org) {
      const { names, choose } = this.orgs;
      const match = names.find((n) => n.toLowerCase() === opts.org!.toLowerCase());
      if (!match) return { text: `No organization "${opts.org}". Choose one of: ${names.join(", ")}`, failed: true };
      this.orgs = undefined;
      choose(match);
    }
    if (this.state === "idle") {
      this.log = [];
      this.error = undefined;
      this.state = "running";
      void this.start(opts);
    }

    const deadline = Date.now() + this.waitMs;
    while (this.isRunning() && !this.orgs && Date.now() < deadline) await new Promise((r) => setTimeout(r, 100));

    if (this.orgs) {
      return { text: `Signed in. Ask which organization to use, then call sign_in with org: ${this.orgs.names.join(", ")}`, failed: false };
    }
    if (this.isRunning()) {
      return { text: `Waiting for the browser sign-in. Ask the user to finish it, then call sign_in again.\n${this.log.join("\n")}`, failed: false };
    }
    this.state = "idle";
    if (this.error) return { text: `Sign-in failed: ${this.error}`, failed: true };
    const teams = this.session.teamsEnabled ? "Teams is connected too." : this.log.slice(-4).join("\n");
    return { text: `Signed in to Azure DevOps (${this.session.ado.org}). ${teams}`, failed: false };
  }

  private isRunning() { return this.state === "running"; }

  private async start(opts: SignInOptions): Promise<void> {
    try {
      await this.run(opts, {
        interactive: false,
        log: (l) => this.log.push(l.trim()),
        chooseOrg: (names) => new Promise((choose) => { this.orgs = { names, choose }; }),
      });
      await this.session.reload();
      this.onChange();
    } catch (e) {
      this.error = e instanceof Error ? e.message : String(e);
    } finally {
      this.state = "finished";
    }
  }
}
