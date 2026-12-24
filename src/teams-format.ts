// ─── HTML ⇄ Markdown for Teams messages and work items ───────────────────────
// Adapted from floriscornel/teams-mcp (MIT), see THIRD_PARTY_NOTICES.md.

import { Marked } from "marked";
import TurndownService from "turndown";
import { gfm } from "turndown-plugin-gfm";
import type { MessageMention } from "./graph.ts";

export const escapeHtml = (s: string) =>
  s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/'/g, "&#39;");

// ── Outgoing ──────────────────────────────────────────────────────────────────

const safeUrl = (href: string) => /^(https?:|mailto:)/i.test(href.trim());

// Raw HTML in the source is shown as text, and only web/mail links survive
const marked = new Marked({
  gfm: true,
  breaks: true,
  renderer: {
    html: ({ text }) => escapeHtml(text),
    link({ href, tokens }) {
      const text = this.parser.parseInline(tokens);
      return safeUrl(href) ? `<a href="${escapeHtml(href)}">${text}</a>` : text;
    },
    image: ({ href, text }) =>
      safeUrl(href) ? `<a href="${escapeHtml(href)}">${escapeHtml(text || href)}</a>` : escapeHtml(text),
  },
});

/** Markdown → HTML for Azure DevOps rich text. Text that already is HTML passes through. */
export function markdownToHtml(text: string): string {
  if (/<\/?(p|div|br|ul|ol|li|h[1-6]|table|span|strong|em|b|i|a|img|pre|code)(\s[^>]*)?\/?>/i.test(text)) return text;
  return (marked.parse(text, { async: false }) as string).trim();
}

export interface Mention { mention: string; userId: string; displayName: string }

/**
 * Render a message to Teams HTML with real @mentions. Each "@mention" is swapped for a
 * placeholder before rendering, so Markdown can't mangle names like john_doe or emails.
 */
export function toTeamsHtml(source: string, format: "markdown" | "text", people: Mention[] = []) {
  let text = source.replace(/[]/g, "");
  // Longest first, so "@john" does not eat the start of "@john.doe"
  const sorted = [...people].sort((a, b) => b.mention.length - a.mention.length);
  sorted.forEach((p, i) => {
    const name = p.mention.replace(/^@/, "");
    const parts = text.split(`@"${name}"`).flatMap((s) => s.split(`@${name}`));
    if (parts.length === 1) throw new Error(`"@${name}" is in mentions but not in the message text`);
    text = parts.join(`${i}`);
  });

  const html = format === "markdown"
    ? (marked.parse(text, { async: false }) as string).trim()
    : escapeHtml(text).replace(/\r?\n/g, "<br>");

  // Every <at> needs its own id, even when the same person appears twice
  const mentions: Array<{ id: number; mentionText: string; mentioned: { user: { id: string } } }> = [];
  const content = html.replace(/(\d+)/g, (_, i: string) => {
    const p = sorted[Number(i)]!;
    const id = mentions.length;
    mentions.push({ id, mentionText: p.displayName, mentioned: { user: { id: p.userId } } });
    return `<at id="${id}">${escapeHtml(p.displayName)}</at>`;
  });
  return { content, mentions };
}

// ── Incoming ──────────────────────────────────────────────────────────────────

const turndown = new TurndownService({
  headingStyle: "atx",
  hr: "---",
  bulletListMarker: "-",
  codeBlockStyle: "fenced",
  emDelimiter: "*",
});
turndown.use(gfm);
// Agents read and quote this text, they don't render it: keep foo_bar, not foo\\_bar
turndown.escape = (text) => text;
// Word and Teams wrap every bullet in <p> or <div>, which would put blank lines between them
turndown.addRule("compactList", {
  filter: "li",
  replacement: (content, node) => {
    const list = node.parentNode as unknown as { nodeName?: string; children?: ArrayLike<unknown> } | null;
    const marker = list?.nodeName === "OL" ? `${Array.from(list.children ?? []).indexOf(node) + 1}.` : "-";
    return `${marker} ${content.trim().replace(/\n\s*\n/g, "\n").replace(/\n/g, "\n  ")}\n`;
  },
});
turndown.addRule("teamsMention", {
  filter: (node) => node.nodeName === "AT",
  replacement: (content) => `@${content}`,
});
// Pasted screenshots point at Graph URLs that need a token, so show the ID to download instead
turndown.addRule("teamsImage", {
  filter: "img",
  replacement: (_content, node) => {
    const el = node as unknown as { getAttribute(n: string): string | null };
    const src = el.getAttribute("src") ?? "";
    const hosted = src.match(HOSTED_ID)?.[1];
    if (hosted) return `[image ${hosted}]`;
    const alt = el.getAttribute("alt") ?? "";
    return /^https?:/i.test(src) ? `![${alt}](${src})` : alt;
  },
});

const HOSTED_ID = /hostedContents\/([^/"'\s]+)\/\$value/;

/** IDs of images pasted into a message body. */
export function hostedContentIds(html: string): string[] {
  const ids = [...html.matchAll(new RegExp(HOSTED_ID, "g"))].map((m) => m[1]!);
  return [...new Set(ids)];
}

/** Teams splits "John Doe" into one <at> per word. Join neighbours that are the same user. */
function mergeMentions(html: string, mentions: MessageMention[]): string {
  const userOf = new Map(mentions.map((m) => [String(m.id), m.mentioned?.user?.id]));
  const pair = /<at id="(\d+)">([^<]*)<\/at>(?:&nbsp;| )<at id="(\d+)">([^<]*)<\/at>/g;
  for (;;) {
    const merged = html.replace(pair, (all, a: string, first: string, b: string, second: string) =>
      userOf.get(a) && userOf.get(a) === userOf.get(b) ? `<at id="${a}">${first} ${second}</at>` : all);
    if (merged === html) return html;
    html = merged;
  }
}

export function toMarkdown(html: string | null | undefined, mentions: MessageMention[] = []): string {
  if (!html?.trim()) return "";
  const prepared = mergeMentions(html, mentions)
    .replace(/<\/at>(?=<at\s)/g, "</at> ")
    .replace(/<systemEventMessage\s*\/?>/gi, "")
    .replace(/<attachment[^>]*>(\s*<\/attachment>)?/gi, ""); // listed separately by name
  return turndown.turndown(prepared).replace(/ /g, " ").replace(/[ \t]+$/gm, "").replace(/\n{3,}/g, "\n\n").trim();
}
