// ─── Teams links ("Copy link" on a team, channel, post, reply or chat) ───────
// teams.microsoft.com and teams.cloud.microsoft use the same paths:
//   /l/channel/{channelId}/{name}?groupId={teamId}
//   /l/message/{channelId}/{messageId}?groupId={teamId}&parentMessageId={postId}
//   /l/message/{chatId}/{messageId}?context={"contextType":"chat"}
//   /l/chat/{chatId}/...   /l/chat/0/0?users={emails}   /l/team/{channelId}/...?groupId={teamId}

export interface TeamsTarget {
  chatId?: string;
  teamId?: string;
  channelId?: string;
  messageId?: string;
  parentId?: string; // set when messageId is a reply in a channel thread
  users?: string[];
}

export const isTeamsLink = (s: unknown): s is string =>
  typeof s === "string" && /^<?https:\/\/(teams\.(cloud\.)?microsoft(\.com)?|teams\.live\.com)\//i.test(s.trim());

export function parseTeamsLink(link: string): TeamsTarget {
  const bad = (why: string) => new Error(`${why}: ${link}\nUse "Copy link" on the channel, post, reply or chat in Teams`);
  if (!isTeamsLink(link)) throw bad("Not a Teams link");
  const url = new URL(link.trim().replace(/^<|>$/g, ""));
  const q = url.searchParams;
  const [l, kind, first, second] = url.pathname.split("/").filter(Boolean).map(decodeURIComponent);
  const teamId = q.get("groupId") ?? undefined;
  if (l !== "l") throw bad("This Teams address names no channel, message or chat");

  switch (kind) {
    case "team":
      if (teamId) return { teamId };
      break;
    case "channel":
      if (teamId && first) return { teamId, channelId: first };
      break;
    case "chat": {
      if (first?.startsWith("19:")) return { chatId: first };
      const users = (q.get("users") ?? "").split(",").map((u) => u.trim()).filter(Boolean);
      if (users.length) return { users };
      break;
    }
    case "message": {
      if (!first || !second) break;
      if (!teamId) {
        if (/@thread\.(tacv2|skype)$/i.test(first)) throw bad("This channel link has no groupId, so the team is unknown");
        return { chatId: first, messageId: second };
      }
      const post = q.get("parentMessageId");
      return { teamId, channelId: first, messageId: second, ...(post && post !== second ? { parentId: post } : {}) };
    }
  }
  throw bad("This Teams link has no usable target");
}
