// ─── Shared tool plumbing: results, errors, argument checking ────────────────

import type { Tool, CallToolResult } from "@modelcontextprotocol/sdk/types.js";

export type Args = Record<string, unknown>;

export const ok = (text: string): CallToolResult => ({ content: [{ type: "text", text }] });
export const err = (text: string): CallToolResult => ({ content: [{ type: "text", text }], isError: true });

/** Azure DevOps error with its HTTP status, so hints don't depend on matching text. */
export class ApiError extends Error {
  constructor(readonly status: number, message: string) { super(message); }
}

interface Prop { type?: string; enum?: readonly unknown[] }

// Names agents reach for, mapped to the one the tool uses
const SYNONYMS: Record<string, string> = {
  workItemId: "id", buildId: "id", pullRequestId: "id", prId: "id",
  pipelineId: "pipeline", repository: "repo", repoId: "repo",
  assignee: "assignedTo", limit: "top", offset: "skip",
};

/**
 * Check arguments against the tool's schema and fix harmless slips ("42" for 42, one string
 * for a list). Anything else is an error that says what the tool takes: an argument that is
 * silently ignored gives an agent a wrong answer it has no reason to doubt.
 */
export function checkArgs(tool: Tool, input: Args): Args {
  const props = (tool.inputSchema.properties ?? {}) as Record<string, Prop>;
  const out: Args = {};
  for (const [given, value] of Object.entries(input)) {
    if (value == null) continue;
    const alias = SYNONYMS[given];
    const key = !props[given] && alias && props[alias] ? alias : given;
    const prop = props[key];
    if (!prop && key === "repo" && props["id"]) continue; // a PR ID is enough to find its repo
    if (!prop) {
      const takes = Object.keys(props).join(", ") || "no parameters";
      throw new Error(`${tool.name} has no parameter "${given}". It takes: ${takes}`);
    }
    if (key !== given && input[key] != null) continue;
    out[key] = coerce(tool.name, key, prop, value);
  }
  const missing = (tool.inputSchema.required ?? []).filter((k) => out[k] === undefined || out[k] === "");
  if (missing.length) throw new Error(`${tool.name} needs: ${missing.join(", ")}`);
  return out;
}

function coerce(tool: string, key: string, prop: Prop, value: unknown): unknown {
  const bad = (want: string) => new Error(`${tool}: ${key} must be ${want}, got ${JSON.stringify(value)}`);
  let v = value;
  switch (prop.type) {
    case "number":
      if (typeof v === "string" && /^#?-?\d+(\.\d+)?$/.test(v.trim())) v = Number(v.trim().replace("#", ""));
      if (typeof v !== "number" || !Number.isFinite(v)) throw bad("a number");
      break;
    case "boolean":
      if (v === "true") v = true;
      if (v === "false") v = false;
      if (typeof v !== "boolean") throw bad("true or false");
      break;
    case "string":
      if (typeof v === "number") v = String(v);
      if (typeof v !== "string") throw bad("text");
      break;
    case "array":
      if (typeof v === "string" && v.trim().startsWith("[")) { try { v = JSON.parse(v); } catch { /* a plain string */ } }
      if (!Array.isArray(v)) v = [v];
      break;
    case "object":
      if (typeof v === "string") { try { v = JSON.parse(v); } catch { /* rejected below */ } }
      if (typeof v !== "object" || Array.isArray(v)) throw bad("an object");
      break;
  }
  if (prop.enum && !prop.enum.includes(v)) {
    const match = prop.enum.find((e) => String(e).toLowerCase() === String(v).toLowerCase());
    if (match === undefined) throw bad(`one of ${prop.enum.join(", ")}`);
    v = match;
  }
  return v;
}

/** Find `name` in a list by exact, then unique partial match. Errors list the choices. */
export function pick<T>(kind: string, items: T[], label: (t: T) => string, name: string): T {
  const want = name.trim().toLowerCase();
  const exact = items.find((i) => label(i).toLowerCase() === want);
  if (exact) return exact;
  const partial = items.filter((i) => label(i).toLowerCase().includes(want));
  if (partial.length === 1) return partial[0]!;
  const options = (partial.length ? partial : items).map(label).join(", ");
  throw new Error(`${partial.length ? "Several" : "No"} ${kind} match "${name}". ${partial.length ? "Matches" : "Available"}: ${options || "none"}`);
}

/** Identify a file by its first bytes, since names and headers can lie. */
export function sniff(b: Uint8Array): { type: string; ext: string } {
  const head = Buffer.from(b.subarray(0, 12)).toString("latin1");
  if (head.startsWith("\x89PNG")) return { type: "image/png", ext: ".png" };
  if (head.startsWith("\xFF\xD8\xFF")) return { type: "image/jpeg", ext: ".jpg" };
  if (head.startsWith("GIF8")) return { type: "image/gif", ext: ".gif" };
  if (head.startsWith("RIFF") && head.slice(8) === "WEBP") return { type: "image/webp", ext: ".webp" };
  if (head.startsWith("BM")) return { type: "image/bmp", ext: ".bmp" };
  if (head.startsWith("%PDF")) return { type: "application/pdf", ext: ".pdf" };
  return { type: "application/octet-stream", ext: "" };
}
