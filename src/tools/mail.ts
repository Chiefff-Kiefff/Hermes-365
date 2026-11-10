import { z } from "zod";
import { defineTool, type ToolDef } from "./types.js";
import {
  compact,
  cursor,
  emailList,
  fmtAddr,
  fmtAddrs,
  nextCursor,
  odataString,
  recipients,
  searchString,
  seg,
  top,
  truncate,
} from "./util.js";
import { extractText } from "./extract.js";

const MSG_SELECT =
  "id,subject,from,toRecipients,ccRecipients,receivedDateTime,sentDateTime,isRead,isDraft,hasAttachments,importance,flag,categories,bodyPreview,conversationId,webLink,parentFolderId";

const TEXT_BODY = { Prefer: 'outlook.body-content-type="text"' };

export const WELL_KNOWN_FOLDERS = [
  "inbox",
  "sentitems",
  "drafts",
  "deleteditems",
  "archive",
  "junkemail",
  "outbox",
] as const;

const folderPath = (folder: string) => `/me/mailFolders/${seg(folder)}`;

export function shapeMessage(m: any) {
  return compact({
    id: m.id,
    subject: m.subject,
    from: fmtAddr(m.from),
    to: fmtAddrs(m.toRecipients),
    cc: fmtAddrs(m.ccRecipients),
    received: m.receivedDateTime,
    isRead: m.isRead,
    isDraft: m.isDraft || undefined,
    hasAttachments: m.hasAttachments || undefined,
    importance: m.importance !== "normal" ? m.importance : undefined,
    flag: m.flag?.flagStatus !== "notFlagged" ? m.flag?.flagStatus : undefined,
    categories: m.categories,
    preview: m.bodyPreview,
    conversationId: m.conversationId,
    webLink: m.webLink,
  });
}

const bodyInput = {
  body: z.string().describe("Message body"),
  bodyType: z.enum(["text", "html"]).default("text").describe("Format of body"),
};

export const mailTools: ToolDef<any>[] = [
  defineTool({
    name: "outlook_email_search",
    title: "Search email",
    description:
      "Search or list the signed-in user's Outlook email. With `query`, runs a Microsoft Search (KQL) query " +
      "such as `quarterly report`, `from:alice@contoso.com`, `subject:invoice`, `hasattachments:true`. " +
      "Without `query`, lists the newest messages in `folder`. Returns message summaries; use outlook_get_message for full bodies.",
    write: false,
    input: {
      query: z.string().optional().describe("KQL search query. Omit to list newest messages"),
      folder: z
        .string()
        .optional()
        .describe(`Folder to search: a well-known name (${WELL_KNOWN_FOLDERS.join(", ")}) or folder id. Default: all folders`),
      from: z.string().optional().describe("Only messages from this sender address"),
      unreadOnly: z.boolean().optional().describe("Only unread messages"),
      hasAttachments: z.boolean().optional(),
      receivedAfter: z.string().optional().describe("ISO date/time lower bound on received time"),
      receivedBefore: z.string().optional().describe("ISO date/time upper bound on received time"),
      top: top(15, 50),
      cursor,
    },
    async handler(a, { graph }) {
      if (a.cursor) {
        const page = await graph.get(a.cursor, undefined, TEXT_BODY);
        return { messages: page.value.map(shapeMessage), nextCursor: nextCursor(page) };
      }
      const base = a.folder ? `${folderPath(a.folder)}/messages` : "/me/messages";
      let page: any;
      if (a.query) {
        // $search cannot be combined with $orderby or most $filter clauses; fold filters into KQL.
        const kql = [a.query];
        if (a.from) kql.push(`from:${a.from}`);
        if (a.unreadOnly) kql.push("isread:false");
        if (a.hasAttachments !== undefined) kql.push(`hasattachments:${a.hasAttachments}`);
        if (a.receivedAfter) kql.push(`received>=${a.receivedAfter.slice(0, 10)}`);
        if (a.receivedBefore) kql.push(`received<=${a.receivedBefore.slice(0, 10)}`);
        page = await graph.get(base, { $search: `"${searchString(kql.join(" "))}"`, $select: MSG_SELECT, $top: a.top });
      } else {
        const filters: string[] = [];
        if (a.from) filters.push(`from/emailAddress/address eq ${odataString(a.from)}`);
        if (a.unreadOnly) filters.push("isRead eq false");
        if (a.hasAttachments !== undefined) filters.push(`hasAttachments eq ${a.hasAttachments}`);
        if (a.receivedAfter) filters.push(`receivedDateTime ge ${new Date(a.receivedAfter).toISOString()}`);
        if (a.receivedBefore) filters.push(`receivedDateTime le ${new Date(a.receivedBefore).toISOString()}`);
        // Graph requires properties in $filter to also lead $orderby.
        filters.unshift("receivedDateTime ge 1900-01-01T00:00:00Z");
        page = await graph.get(base, {
          $filter: filters.join(" and "),
          $orderby: "receivedDateTime desc",
          $select: MSG_SELECT,
          $top: a.top,
        });
      }
      return { messages: page.value.map(shapeMessage), nextCursor: nextCursor(page) };
    },
  }),

  defineTool({
    name: "outlook_get_message",
    title: "Read email",
    description: "Get a single email by id, including its full plain-text body and attachment list.",
    write: false,
    input: {
      id: z.string().describe("Message id"),
      maxBodyChars: z.number().int().min(100).max(200_000).optional().describe("Truncate body to this many characters"),
    },
    async handler(a, { graph, cfg }) {
      const m = await graph.get(
        `/me/messages/${seg(a.id)}`,
        { $select: `${MSG_SELECT},body,bccRecipients,replyTo` },
        TEXT_BODY,
      );
      let attachments: any[] = [];
      if (m.hasAttachments) {
        const att = await graph.get(`/me/messages/${seg(a.id)}/attachments`, {
          $select: "id,name,contentType,size,isInline",
        });
        attachments = att.value.map((x: any) =>
          compact({ id: x.id, name: x.name, contentType: x.contentType, size: x.size, inline: x.isInline || undefined }),
        );
      }
      return {
        ...shapeMessage(m),
        bcc: fmtAddrs(m.bccRecipients),
        replyTo: fmtAddrs(m.replyTo),
        body: truncate(m.body?.content, a.maxBodyChars ?? cfg.tools.maxContentChars),
        attachments,
      };
    },
  }),

  defineTool({
    name: "outlook_get_thread",
    title: "Read email conversation",
    description: "Get all messages in an email conversation (thread), oldest first, with plain-text bodies.",
    write: false,
    input: {
      conversationId: z.string().describe("conversationId from a message"),
      top: top(25, 50),
      maxBodyChars: z.number().int().min(100).max(50_000).default(4000).describe("Truncate each body"),
    },
    async handler(a, { graph }) {
      const page = await graph.get(
        "/me/messages",
        { $filter: `conversationId eq ${odataString(a.conversationId)}`, $select: `${MSG_SELECT},body`, $top: a.top },
        TEXT_BODY,
      );
      const msgs = [...page.value].sort((x: any, y: any) =>
        String(x.receivedDateTime).localeCompare(String(y.receivedDateTime)),
      );
      return {
        messages: msgs.map((m: any) => ({ ...shapeMessage(m), preview: undefined, body: truncate(m.body?.content, a.maxBodyChars) })),
      };
    },
  }),

  defineTool({
    name: "outlook_list_folders",
    title: "List mail folders",
    description: "List the user's top-level mail folders (or child folders of parentFolder) with item counts.",
    write: false,
    input: {
      parentFolder: z.string().optional().describe("Parent folder id or well-known name"),
      top: top(50, 100),
    },
    async handler(a, { graph }) {
      const path = a.parentFolder ? `${folderPath(a.parentFolder)}/childFolders` : "/me/mailFolders";
      const page = await graph.get(path, {
        $top: a.top,
        $select: "id,displayName,totalItemCount,unreadItemCount,childFolderCount",
      });
      return { folders: page.value };
    },
  }),

  defineTool({
    name: "outlook_get_attachment",
    title: "Read email attachment",
    description:
      "Download an email attachment and return its text content (PDF, Word, Office via conversion, text, CSV, JSON, HTML).",
    write: false,
    input: { messageId: z.string(), attachmentId: z.string() },
    async handler(a, { graph, cfg }) {
      const att = await graph.get(`/me/messages/${seg(a.messageId)}/attachments/${seg(a.attachmentId)}`);
      if (att["@odata.type"] !== "#microsoft.graph.fileAttachment" || !att.contentBytes) {
        return { name: att.name, contentType: att.contentType, note: "Attachment is not a file (e.g. an attached item or link)" };
      }
      const bytes = Buffer.from(att.contentBytes, "base64");
      const text = await extractText(new Uint8Array(bytes), att.contentType ?? "", att.name ?? "");
      return compact({
        name: att.name,
        contentType: att.contentType,
        size: att.size,
        content: text === undefined ? undefined : truncate(text, cfg.tools.maxContentChars),
        note: text === undefined ? "Binary content type; text could not be extracted" : undefined,
      });
    },
  }),

  // ---------------------------------------------------------------- write tools
  defineTool({
    name: "outlook_create_draft",
    title: "Create email draft",
    description: "Create a draft email in the Drafts folder. Returns the draft id (send it with outlook_send_mail).",
    write: true,
    input: {
      to: emailList("To recipients"),
      cc: emailList("Cc recipients").optional(),
      bcc: emailList("Bcc recipients").optional(),
      subject: z.string(),
      ...bodyInput,
      importance: z.enum(["low", "normal", "high"]).optional(),
    },
    async handler(a, { graph }) {
      const m = await graph.post("/me/messages", {
        subject: a.subject,
        body: { contentType: a.bodyType, content: a.body },
        toRecipients: recipients(a.to),
        ccRecipients: recipients(a.cc),
        bccRecipients: recipients(a.bcc),
        importance: a.importance,
      });
      return { id: m.id, webLink: m.webLink, status: "draft created" };
    },
  }),

  defineTool({
    name: "outlook_send_mail",
    title: "Send email",
    description:
      "Send an email as the signed-in user. Either pass `draftId` to send an existing draft, or pass to/subject/body to compose and send directly.",
    write: true,
    input: {
      draftId: z.string().optional().describe("Send this existing draft (other fields ignored)"),
      to: emailList("To recipients").optional(),
      cc: emailList("Cc recipients").optional(),
      bcc: emailList("Bcc recipients").optional(),
      subject: z.string().optional(),
      body: z.string().optional(),
      bodyType: z.enum(["text", "html"]).default("text"),
      saveToSentItems: z.boolean().default(true),
    },
    async handler(a, { graph }) {
      if (a.draftId) {
        await graph.post(`/me/messages/${seg(a.draftId)}/send`);
        return { status: "sent", draftId: a.draftId };
      }
      if (!a.to?.length || !a.subject || a.body === undefined) {
        throw new Error("Provide draftId, or to + subject + body");
      }
      await graph.post("/me/sendMail", {
        message: {
          subject: a.subject,
          body: { contentType: a.bodyType, content: a.body },
          toRecipients: recipients(a.to),
          ccRecipients: recipients(a.cc),
          bccRecipients: recipients(a.bcc),
        },
        saveToSentItems: a.saveToSentItems,
      });
      return { status: "sent", to: a.to, subject: a.subject };
    },
  }),

  defineTool({
    name: "outlook_reply",
    title: "Reply to email",
    description:
      "Reply (or reply-all) to an email. By default creates a reply draft for review; set send=true to send immediately.",
    write: true,
    input: {
      messageId: z.string(),
      comment: z.string().describe("Reply text (placed above the quoted original)"),
      replyAll: z.boolean().default(false),
      send: z.boolean().default(false).describe("Send now instead of creating a draft"),
    },
    async handler(a, { graph }) {
      const action = a.replyAll ? "replyAll" : "reply";
      if (a.send) {
        await graph.post(`/me/messages/${seg(a.messageId)}/${action}`, { comment: a.comment });
        return { status: "sent" };
      }
      const draft = await graph.post(
        `/me/messages/${seg(a.messageId)}/${a.replyAll ? "createReplyAll" : "createReply"}`,
        { comment: a.comment },
      );
      return { status: "draft created", id: draft.id, webLink: draft.webLink };
    },
  }),

  defineTool({
    name: "outlook_forward",
    title: "Forward email",
    description: "Forward an email. Creates a draft by default; set send=true to send immediately.",
    write: true,
    input: {
      messageId: z.string(),
      to: emailList("Recipients"),
      comment: z.string().default(""),
      send: z.boolean().default(false),
    },
    async handler(a, { graph }) {
      const payload = { comment: a.comment, toRecipients: recipients(a.to) };
      if (a.send) {
        await graph.post(`/me/messages/${seg(a.messageId)}/forward`, payload);
        return { status: "sent" };
      }
      const draft = await graph.post(`/me/messages/${seg(a.messageId)}/createForward`, payload);
      return { status: "draft created", id: draft.id, webLink: draft.webLink };
    },
  }),

  defineTool({
    name: "outlook_update_message",
    title: "Update email",
    description: "Mark an email read/unread, flag it, set categories or importance.",
    write: true,
    idempotent: true,
    input: {
      id: z.string(),
      isRead: z.boolean().optional(),
      flag: z.enum(["notFlagged", "flagged", "complete"]).optional(),
      categories: z.array(z.string()).optional().describe("Replace the message categories"),
      importance: z.enum(["low", "normal", "high"]).optional(),
    },
    async handler(a, { graph }) {
      const patch = compact({
        isRead: a.isRead,
        flag: a.flag ? { flagStatus: a.flag } : undefined,
        categories: a.categories,
        importance: a.importance,
      });
      if (a.categories && a.categories.length === 0) (patch as any).categories = [];
      const m = await graph.patch(`/me/messages/${seg(a.id)}`, patch);
      return shapeMessage(m);
    },
  }),

  defineTool({
    name: "outlook_move_message",
    title: "Move email",
    description: "Move an email to another folder (well-known name such as archive or deleteditems, or a folder id).",
    write: true,
    input: { id: z.string(), destinationFolder: z.string() },
    async handler(a, { graph }) {
      const m = await graph.post(`/me/messages/${seg(a.id)}/move`, { destinationId: a.destinationFolder });
      return { status: "moved", newId: m.id, folderId: m.parentFolderId };
    },
  }),
];
