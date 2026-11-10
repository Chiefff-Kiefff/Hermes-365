import { z } from "zod";
import { defineTool, type ToolDef } from "./types.js";
import { compact, cursor, htmlToText, nextCursor, seg, top, truncate } from "./util.js";
import { searchQuery } from "./files.js";

export function shapeChatMessage(m: any, max = 4000) {
  return compact({
    id: m.id,
    from: m.from?.user?.displayName ?? m.from?.application?.displayName,
    created: m.createdDateTime,
    edited: m.lastEditedDateTime ?? undefined,
    subject: m.subject,
    text: truncate(m.body?.contentType === "html" ? htmlToText(m.body?.content) : m.body?.content, max),
    attachments: (m.attachments ?? []).map((x: any) => x.name).filter(Boolean),
    replyToId: m.replyToId,
    webUrl: m.webUrl,
    deleted: m.deletedDateTime ? true : undefined,
  });
}

const msgBody = {
  content: z.string().min(1).describe("Message text"),
  contentType: z.enum(["text", "html"]).default("text"),
};

export const teamsTools: ToolDef<any>[] = [
  defineTool({
    name: "teams_list_teams",
    title: "List my teams",
    description: "List the Microsoft Teams teams the user is a member of.",
    write: false,
    input: {},
    async handler(_a, { graph }) {
      const page = await graph.get("/me/joinedTeams", { $select: "id,displayName,description" });
      return { teams: page.value.map((t: any) => compact({ id: t.id, name: t.displayName, description: t.description })) };
    },
  }),

  defineTool({
    name: "teams_list_channels",
    title: "List team channels",
    description: "List channels in a team.",
    write: false,
    input: { teamId: z.string() },
    async handler(a, { graph }) {
      const page = await graph.get(`/teams/${seg(a.teamId)}/channels`, { $select: "id,displayName,description,membershipType,webUrl" });
      return {
        channels: page.value.map((c: any) =>
          compact({ id: c.id, name: c.displayName, description: c.description, membership: c.membershipType, webUrl: c.webUrl }),
        ),
      };
    },
  }),

  defineTool({
    name: "teams_list_channel_messages",
    title: "Read channel messages",
    description: "List recent messages (thread roots) in a Teams channel, optionally with their replies.",
    write: false,
    input: {
      teamId: z.string(),
      channelId: z.string(),
      includeReplies: z.boolean().default(false),
      top: top(20, 50),
      cursor,
    },
    async handler(a, { graph }) {
      const page = a.cursor
        ? await graph.get(a.cursor)
        : await graph.get(`/teams/${seg(a.teamId)}/channels/${seg(a.channelId)}/messages`, {
            $top: a.top,
            $expand: a.includeReplies ? "replies" : undefined,
          });
      return {
        messages: page.value.map((m: any) => ({
          ...shapeChatMessage(m),
          replies: a.includeReplies ? (m.replies ?? []).map((r: any) => shapeChatMessage(r, 1500)) : undefined,
        })),
        nextCursor: nextCursor(page),
      };
    },
  }),

  defineTool({
    name: "teams_list_chats",
    title: "List my chats",
    description: "List the user's recent Teams chats (1:1, group and meeting chats) with members and last message preview.",
    write: false,
    input: { top: top(20, 50), cursor },
    async handler(a, { graph }) {
      const page = a.cursor
        ? await graph.get(a.cursor)
        : await graph.get("/me/chats", {
            $top: a.top,
            $expand: "members,lastMessagePreview",
            $orderby: "lastMessagePreview/createdDateTime desc",
          });
      return {
        chats: page.value.map((c: any) =>
          compact({
            id: c.id,
            type: c.chatType,
            topic: c.topic,
            members: (c.members ?? []).map((m: any) => m.displayName).filter(Boolean),
            lastMessage: c.lastMessagePreview
              ? `${c.lastMessagePreview.from?.user?.displayName ?? ""} @ ${c.lastMessagePreview.createdDateTime}: ${truncate(
                  htmlToText(c.lastMessagePreview.body?.content),
                  200,
                )}`
              : undefined,
            webUrl: c.webUrl,
          }),
        ),
        nextCursor: nextCursor(page),
      };
    },
  }),

  defineTool({
    name: "teams_list_chat_messages",
    title: "Read chat messages",
    description: "List recent messages in a Teams chat (newest first).",
    write: false,
    input: { chatId: z.string(), top: top(30, 50), cursor },
    async handler(a, { graph }) {
      const page = a.cursor
        ? await graph.get(a.cursor)
        : await graph.get(`/me/chats/${seg(a.chatId)}/messages`, { $top: a.top, $orderby: "createdDateTime desc" });
      return {
        messages: page.value.filter((m: any) => m.messageType === "message" || !m.messageType).map((m: any) => shapeChatMessage(m)),
        nextCursor: nextCursor(page),
      };
    },
  }),

  defineTool({
    name: "teams_search_messages",
    title: "Search Teams messages",
    description: "Search the user's Teams chat and channel messages (Microsoft Search, KQL supported).",
    write: false,
    input: { query: z.string().min(1), top: top(15, 50), offset: z.number().int().min(0).default(0) },
    async handler(a, ctx) {
      const r = await searchQuery(ctx, ["chatMessage"], a.query, a.top, a.offset);
      return {
        total: r.total,
        nextOffset: r.more ? a.offset + r.hits.length : undefined,
        messages: r.hits.map((h) =>
          compact({
            id: h.resource?.id,
            chatId: h.resource?.chatId,
            teamId: h.resource?.channelIdentity?.teamId,
            channelId: h.resource?.channelIdentity?.channelId,
            from: h.resource?.from?.emailAddress?.name,
            created: h.resource?.createdDateTime,
            summary: h.summary?.replace(/<\/?c0>|<ddd\/>/g, ""),
            webUrl: h.resource?.webLink,
          }),
        ),
      };
    },
  }),

  // ---------------------------------------------------------------- write tools
  defineTool({
    name: "teams_send_chat_message",
    title: "Send chat message",
    description: "Send a message to a Teams chat as the user.",
    write: true,
    input: { chatId: z.string(), ...msgBody },
    async handler(a, { graph }) {
      const m = await graph.post(`/chats/${seg(a.chatId)}/messages`, { body: { contentType: a.contentType, content: a.content } });
      return { status: "sent", id: m.id, webUrl: m.webUrl };
    },
  }),

  defineTool({
    name: "teams_send_channel_message",
    title: "Post to channel",
    description: "Post a new message to a Teams channel, or reply to a thread when replyToMessageId is given.",
    write: true,
    input: {
      teamId: z.string(),
      channelId: z.string(),
      replyToMessageId: z.string().optional(),
      subject: z.string().optional().describe("Subject for a new thread"),
      ...msgBody,
    },
    async handler(a, { graph }) {
      const base = `/teams/${seg(a.teamId)}/channels/${seg(a.channelId)}/messages`;
      const path = a.replyToMessageId ? `${base}/${seg(a.replyToMessageId)}/replies` : base;
      const m = await graph.post(
        path,
        compact({ subject: a.replyToMessageId ? undefined : a.subject, body: { contentType: a.contentType, content: a.content } }),
      );
      return { status: "posted", id: m.id, webUrl: m.webUrl };
    },
  }),
];
