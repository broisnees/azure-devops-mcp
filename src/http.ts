// ─── HTTP shared by the Azure DevOps and Graph clients ───────────────────────

const IDLE_MS = 60_000;
const TIMEOUT_MS = 30_000;
const LONGEST_WAIT_MS = 15_000; // MCP clients give up on a call after about a minute
export const MAX_RETRIES = 3;

/**
 * Node closes an idle connection after 4 seconds, and an agent's calls are usually further
 * apart than that, so nearly every call paid for a new TLS handshake (about 200 ms against 65).
 * Azure keeps its side open for at least a minute. Node has no public setting for this without
 * adding undici as a dependency, so if the symbol ever moves this does nothing.
 */
export async function keepConnectionsOpen(): Promise<void> {
  try {
    await fetch("data:,"); // Node creates its dispatcher on the first fetch
    const key = Symbol.for("undici.globalDispatcher.1");
    const g = globalThis as unknown as Record<symbol, { constructor: new (o: object) => object } | undefined>;
    const Agent = g[key]?.constructor;
    if (Agent) g[key] = new Agent({ keepAliveTimeout: IDLE_MS, keepAliveMaxTimeout: IDLE_MS }) as never;
  } catch { /* the default connections still work */ }
}

export const sleep = (ms: number) => new Promise<void>((r) => setTimeout(r, ms));

/** No usable answer: offline, connection dropped, or too slow. */
export class NetworkError extends Error {
  constructor(message: string, readonly timedOut: boolean) { super(message); }
}

/** One request with a time limit, and a reason when it fails instead of "fetch failed". */
export async function send(
  url: string, init: RequestInit = {}, isRead = !init.method || init.method === "GET", timeoutMs = TIMEOUT_MS,
): Promise<Response> {
  try {
    return await fetch(url, { ...init, signal: AbortSignal.timeout(timeoutMs) });
  } catch (e) {
    const { name, message, cause } = e as Error & { cause?: { code?: string; message?: string } };
    const timedOut = name === "TimeoutError";
    const why = timedOut ? `no answer in ${timeoutMs / 1000}s` : cause?.code ?? cause?.message ?? message;
    const wrote = !isRead ? ". The change may have gone through, so check before repeating it" : "";
    throw new NetworkError(`Could not reach ${new URL(url).hostname}: ${why}${wrote}`, timedOut);
  }
}

/** How long to wait before retry number `attempt`, or undefined when the server wants too long. */
export function retryDelay(res: Response | undefined, attempt: number): number | undefined {
  const asked = Number(res?.headers.get("retry-after")) * 1000;
  if (asked > 0) return asked <= LONGEST_WAIT_MS ? asked : undefined;
  return Math.round(300 * 2 ** attempt * (0.75 + Math.random() * 0.5));
}
