// ─── In-process TTL cache ─────────────────────────────────────────────────────
// Things that rarely change are kept for long, things people edit only briefly.

interface Entry { data: unknown; expires: number; size: number }

const S = 1000, M = 60 * S, H = 60 * M;
export const TTL = {
  LIVE: 30 * S,   // work items, query results, files on a branch: others can change them
  SPRINT: 5 * M,  // current sprint, repos, pipelines, Teams channels
  SETUP: 30 * M,  // teams, boards, sprint lists, paths
  STABLE: H,      // people, project settings
  FIXED: 24 * H,  // content at a commit, logs of a finished build: can never change
} as const;

const MAX_ENTRIES = 1000;
const MAX_TEXT = 40_000_000; // characters of cached file and log text

export class Cache {
  private store = new Map<string, Entry>(); // oldest use first
  private pending = new Map<string, Promise<unknown>>();
  private text = 0;

  /** Cached value if fresh. Otherwise fetch it, once for callers that ask at the same time. */
  getOrFetch<T>(key: string, ttlMs: number, fetcher: () => Promise<T>): Promise<T> {
    const hit = this.store.get(key);
    if (hit && hit.expires > Date.now()) {
      this.store.delete(key); // re-insert as most recently used
      this.store.set(key, hit);
      return Promise.resolve(hit.data as T);
    }
    const running = this.pending.get(key);
    if (running) return running as Promise<T>;

    const p: Promise<T> = fetcher().then(
      (data) => {
        // Invalidated while loading means this may predate a write, so it is not kept
        if (this.pending.get(key) === p) { this.pending.delete(key); this.set(key, ttlMs, data); }
        return data;
      },
      (e) => { if (this.pending.get(key) === p) this.pending.delete(key); throw e; },
    );
    this.pending.set(key, p);
    return p;
  }

  set(key: string, ttlMs: number, data: unknown): void {
    this.drop(key);
    const size = typeof data === "string" ? data.length : 0;
    this.store.set(key, { data, expires: Date.now() + ttlMs, size });
    this.text += size;
    for (const oldest of this.store.keys()) {
      if (this.store.size <= MAX_ENTRIES && this.text <= MAX_TEXT) break;
      this.drop(oldest);
    }
  }

  /** Drop one key and every key under it ("wi" also drops "wi:42"), or everything. */
  invalidate(prefix?: string): void {
    const match = (k: string) => prefix === undefined || k === prefix || k.startsWith(`${prefix}:`);
    for (const k of [...this.store.keys()]) if (match(k)) this.drop(k);
    for (const k of [...this.pending.keys()]) if (match(k)) this.pending.delete(k);
  }

  private drop(key: string): void {
    this.text -= this.store.get(key)?.size ?? 0;
    this.store.delete(key);
  }
}
