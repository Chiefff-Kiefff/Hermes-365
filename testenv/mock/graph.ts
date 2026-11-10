/**
 * Minimal in-memory mock of the Microsoft Graph v1.0 endpoints used by Hermes 365.
 * Data is per user (keyed by the `oid` in the Graph access token). NOT for production.
 */
import { randomUUID } from "node:crypto";
import express, { type Request, type Response, type Router } from "express";
import type { MockEntra, MockUser } from "./entra.js";
import { USERS } from "./entra.js";

type Obj = Record<string, any>;

interface Mailbox {
  messages: Obj[];
  events: Obj[];
  files: Obj[]; // driveItems with content
  chats: Obj[];
  sent: Obj[];
}

const DRIVE_PREFIX = "drive-";
const iso = (offsetMin: number) => new Date(Date.now() + offsetMin * 60_000).toISOString().replace(/\.\d+Z$/, "Z");

function seed(u: MockUser): Mailbox {
  const other = USERS.find((x) => x.tid === u.tid && x.oid !== u.oid)!;
  const driveId = DRIVE_PREFIX + u.oid;
  const addr = (x: MockUser) => ({ emailAddress: { name: x.name, address: x.upn } });
  const msg = (i: number, o: Obj): Obj => ({
    id: `msg-${u.oid.slice(-4)}-${i}`,
    conversationId: `conv-${u.oid.slice(-4)}-${o.conv ?? i}`,
    parentFolderId: o.folder ?? "inbox",
    isRead: false,
    isDraft: false,
    hasAttachments: false,
    importance: "normal",
    flag: { flagStatus: "notFlagged" },
    categories: [],
    toRecipients: [addr(u)],
    ccRecipients: [],
    bccRecipients: [],
    replyTo: [],
    from: addr(other),
    webLink: `https://outlook.office.com/mail/id/${i}`,
    attachments: [],
    ...o,
    bodyPreview: String(o.body).slice(0, 120),
    body: { contentType: "text", content: o.body },
  });
  const file = (id: string, name: string, path: string, content: string, mimeType: string): Obj => ({
    id,
    name,
    size: Buffer.byteLength(content),
    webUrl: `https://contoso.sharepoint.com/personal/${u.upn.split("@")[0]}/Documents${path}/${name}`,
    lastModifiedDateTime: iso(-600),
    lastModifiedBy: { user: { displayName: other.name } },
    file: { mimeType },
    parentReference: { driveId, path: `/drive/root:${path}` },
    content,
  });
  return {
    messages: [
      msg(1, {
        subject: "Q3 budget review",
        receivedDateTime: iso(-60),
        body: `Hi ${u.name.split(" ")[0]}, attached is the Q3 budget. Please review the marketing line items by Friday.`,
        hasAttachments: true,
        attachments: [
          {
            "@odata.type": "#microsoft.graph.fileAttachment",
            id: "att-1",
            name: "budget.csv",
            contentType: "text/csv",
            size: 42,
            isInline: false,
            contentBytes: Buffer.from("line,amount\nmarketing,12000\nsales,8000\n").toString("base64"),
          },
        ],
      }),
      msg(2, { subject: "Lunch on Thursday?", receivedDateTime: iso(-180), body: "Want to grab lunch Thursday at noon?", isRead: true }),
      msg(3, { subject: "RE: Q3 budget review", conv: 1, receivedDateTime: iso(-30), body: "Following up on the budget question." }),
      msg(4, { subject: "Project Hermes kickoff notes", receivedDateTime: iso(-2000), body: "Notes from the Hermes kickoff: scope, timeline, owners.", folder: "archive", isRead: true }),
    ],
    events: [
      {
        id: `evt-${u.oid.slice(-4)}-1`,
        subject: "Weekly sync",
        start: { dateTime: iso(60 * 24).slice(0, 19), timeZone: "UTC" },
        end: { dateTime: iso(60 * 24 + 30).slice(0, 19), timeZone: "UTC" },
        isAllDay: false,
        location: { displayName: "Teams" },
        organizer: addr(other),
        attendees: [{ ...addr(u), type: "required", status: { response: "none" } }],
        isOnlineMeeting: true,
        onlineMeeting: { joinUrl: "https://teams.microsoft.com/l/meetup-join/mock" },
        isOrganizer: false,
        responseStatus: { response: "notResponded" },
        showAs: "busy",
        type: "singleInstance",
        webLink: "https://outlook.office.com/calendar/item/1",
        bodyPreview: "Weekly project sync",
        body: { contentType: "text", content: "Weekly project sync. Agenda: status, risks." },
      },
      {
        id: `evt-${u.oid.slice(-4)}-2`,
        subject: "Budget planning",
        start: { dateTime: iso(60 * 48).slice(0, 19), timeZone: "UTC" },
        end: { dateTime: iso(60 * 49).slice(0, 19), timeZone: "UTC" },
        isAllDay: false,
        location: { displayName: "Room 4" },
        organizer: addr(u),
        attendees: [{ ...addr(other), type: "required", status: { response: "accepted" } }],
        isOrganizer: true,
        responseStatus: { response: "organizer" },
        showAs: "busy",
        type: "singleInstance",
        webLink: "https://outlook.office.com/calendar/item/2",
        bodyPreview: "Plan FY budget",
        body: { contentType: "text", content: "Plan FY budget." },
      },
    ],
    files: [
      { id: "folder-docs", name: "Documents", folder: { childCount: 2 }, parentReference: { driveId, path: "/drive/root:" }, webUrl: "https://contoso.sharepoint.com/docs", lastModifiedDateTime: iso(-100) },
      file("file-plan", "Plan.md", "/Documents", "# Hermes plan\n\n1. Build MCP server\n2. Register Entra app\n3. Connect Bifrost\n", "text/markdown"),
      file("file-notes", "notes.txt", "/Documents", "Meeting notes: budget approved for Q3.", "text/plain"),
      file("file-root", "readme.txt", "", `OneDrive of ${u.name}`, "text/plain"),
    ],
    chats: [
      {
        id: `19:chat-${u.oid.slice(-4)}@unq.gbl.spaces`,
        chatType: "oneOnOne",
        topic: null,
        webUrl: "https://teams.microsoft.com/l/chat/1",
        members: [{ displayName: u.name }, { displayName: other.name }],
        messages: [
          { id: "cm-1", messageType: "message", createdDateTime: iso(-20), from: { user: { displayName: other.name } }, body: { contentType: "html", content: "<p>Did you see the <b>budget</b> email?</p>" } },
          { id: "cm-2", messageType: "message", createdDateTime: iso(-10), from: { user: { displayName: u.name } }, body: { contentType: "text", content: "Yes, reviewing now." } },
        ],
      },
    ],
    sent: [],
  };
}

const TEAMS = [{ id: "team-1", displayName: "Hermes Project", description: "Project team" }];
const CHANNELS: Obj[] = [
  {
    id: "19:general@thread.tacv2",
    displayName: "General",
    membershipType: "standard",
    webUrl: "https://teams.microsoft.com/l/channel/general",
    messages: [
      {
        id: "chm-1",
        messageType: "message",
        createdDateTime: iso(-300),
        subject: "Kickoff",
        from: { user: { displayName: "Bob Builder" } },
        body: { contentType: "html", content: "<p>Welcome to the Hermes project!</p>" },
        replies: [{ id: "chm-1-r1", createdDateTime: iso(-290), from: { user: { displayName: "Alice Admin" } }, body: { contentType: "text", content: "Thanks!" } }],
      },
    ],
  },
];
const SITES = [{ id: "contoso.sharepoint.com,site-1,web-1", displayName: "Finance", name: "finance", webUrl: "https://contoso.sharepoint.com/sites/finance", description: "Finance team site" }];

export class MockGraph {
  readonly boxes = new Map<string, Mailbox>();
  /** Request log for assertions: method + path + user. */
  readonly calls: { method: string; path: string; upn: string }[] = [];
  private throttled = new Set<string>();

  constructor(private readonly entra: MockEntra, private readonly baseUrl: string) {}

  reset() {
    this.boxes.clear();
    this.calls.length = 0;
    this.throttled.clear();
  }

  box(u: MockUser): Mailbox {
    let b = this.boxes.get(u.oid);
    if (!b) this.boxes.set(u.oid, (b = seed(u)));
    return b;
  }

  router(): Router {
    const r = express.Router();
    r.use(express.json({ limit: "10mb" }));
    r.use(express.raw({ type: () => true, limit: "10mb" }));

    // Auth: validate Graph token minted by the mock Entra OBO grant.
    r.use(async (req: Request, res: Response, next) => {
      const m = /^Bearer (.+)$/.exec(req.headers.authorization ?? "");
      if (!m) return void gerr(res, 401, "InvalidAuthenticationToken", "Access token is empty.");
      try {
        const p = await this.entra.verify(m[1]);
        if (p.aud !== "https://graph.microsoft.com") throw new Error("Invalid audience");
        if (this.entra.isRevoked(p.oid, p.iat)) throw new Error("Lifetime validation failed, the token is revoked (CAE).");
        const user = USERS.find((u) => u.oid === p.oid);
        if (!user) throw new Error("unknown user");
        (req as any).user = user;
        this.calls.push({ method: req.method, path: req.path, upn: user.upn });
        next();
      } catch (e) {
        gerr(res, 401, "InvalidAuthenticationToken", (e as Error).message);
      }
    });

    const U = (req: Request) => (req as any).user as MockUser;
    const B = (req: Request) => this.box(U(req));
    const page = (req: Request, res: Response, items: Obj[], select?: boolean) => {
      const topN = Number(req.query.$top ?? 10);
      const skip = Number(req.query.$skip ?? 0);
      const slice = items.slice(skip, skip + topN).map((i) => (select ? pick(i, String(req.query.$select ?? "")) : strip(i)));
      const out: Obj = { value: slice };
      if (skip + topN < items.length) {
        const u = new URL(this.baseUrl + req.originalUrl.replace(/^.*?\/v1\.0/, "/graph/v1.0"));
        u.searchParams.set("$skip", String(skip + topN));
        out["@odata.nextLink"] = u.toString();
      }
      res.json(out);
    };

    // ---------------------------------------------------------- users / people
    const profile = (u: MockUser) => ({
      id: u.oid,
      displayName: u.name,
      mail: u.upn,
      userPrincipalName: u.upn,
      jobTitle: u.upn.startsWith("alice") ? "IT Director" : "Engineer",
      department: "IT",
      officeLocation: "HQ",
      businessPhones: ["+1 555 0100"],
    });
    r.get("/me", (req, res) => res.json(profile(U(req))));
    r.get("/me/mailboxSettings", (_req, res) =>
      res.json({ timeZone: "Central Standard Time", workingHours: { daysOfWeek: ["monday", "friday"], startTime: "08:00:00", endTime: "17:00:00" } }),
    );
    r.get("/users/:id", (req, res) => {
      const u = USERS.find((x) => x.oid === req.params.id || x.upn === req.params.id.toLowerCase());
      if (!u || u.tid !== U(req).tid) return gerr(res, 404, "Request_ResourceNotFound", `Resource '${req.params.id}' does not exist`);
      res.json(profile(u));
    });
    r.get("/users/:id/manager", (req, res) => res.json(profile(USERS[0])));
    r.get("/users/:id/directReports", (req, res) => res.json({ value: [profile(USERS[1])] }));
    r.get("/me/people", (req, res) => {
      const q = String(req.query.$search ?? "").replace(/"/g, "").toLowerCase();
      if (q === "throttle" && !this.throttled.has(U(req).oid)) {
        this.throttled.add(U(req).oid);
        res.setHeader("Retry-After", "1");
        return gerr(res, 429, "TooManyRequests", "Throttled (mock)");
      }
      const ppl = USERS.filter((u) => u.tid === U(req).tid && (q === "throttle" || u.name.toLowerCase().includes(q) || u.upn.includes(q)));
      res.json({
        value: ppl.map((u) => ({ id: u.oid, displayName: u.name, scoredEmailAddresses: [{ address: u.upn }], jobTitle: "Engineer", personType: { subclass: "OrganizationUser" } })),
      });
    });

    // ---------------------------------------------------------- mail
    const listMessages = (req: Request, res: Response, folder?: string) => {
      let items = B(req).messages.filter((m) => !folder || m.parentFolderId === folder);
      const search = String(req.query.$search ?? "").replace(/^"|"$/g, "").toLowerCase();
      const filter = String(req.query.$filter ?? "");
      if (search) {
        if (req.query.$orderby) return gerr(res, 400, "ErrorInvalidUrlQuery", "The query parameter '$orderBy' is not supported with '$search'.");
        const terms = search.split(/\s+/).filter((t) => !t.includes(":") && !t.includes(">=") && !t.includes("<="));
        const from = /from:(\S+)/.exec(search)?.[1];
        items = items.filter(
          (m) =>
            terms.every((t) => `${m.subject} ${m.body.content}`.toLowerCase().includes(t)) &&
            (!from || m.from.emailAddress.address === from) &&
            (!search.includes("isread:false") || !m.isRead),
        );
      }
      if (filter) {
        const conv = /conversationId eq '([^']+)'/.exec(filter)?.[1];
        if (conv) items = items.filter((m) => m.conversationId === conv);
        if (filter.includes("isRead eq false")) items = items.filter((m) => !m.isRead);
        const from = /from\/emailAddress\/address eq '([^']+)'/.exec(filter)?.[1];
        if (from) items = items.filter((m) => m.from.emailAddress.address === from);
        if (req.query.$orderby && !filter.startsWith("receivedDateTime")) {
          return gerr(res, 400, "InefficientFilter", "The restriction or sort order is too complex for this operation.");
        }
      }
      items = [...items].sort((a, b) => String(b.receivedDateTime).localeCompare(String(a.receivedDateTime)));
      page(req, res, items, true);
    };
    r.get("/me/messages", (req, res) => listMessages(req, res));
    r.get("/me/mailFolders/:f/messages", (req, res) => listMessages(req, res, req.params.f));
    r.get("/me/mailFolders", (req, res) =>
      res.json({
        value: ["inbox", "archive", "sentitems", "drafts"].map((f) => ({
          id: f,
          displayName: f,
          totalItemCount: B(req).messages.filter((m) => m.parentFolderId === f).length,
          unreadItemCount: B(req).messages.filter((m) => m.parentFolderId === f && !m.isRead).length,
          childFolderCount: 0,
        })),
      }),
    );
    const findMsg = (req: Request, res: Response) => {
      const m = B(req).messages.find((x) => x.id === req.params.id);
      if (!m) gerr(res, 404, "ErrorItemNotFound", "The specified object was not found in the store.");
      return m;
    };
    r.get("/me/messages/:id", (req, res) => {
      const m = findMsg(req, res);
      if (m) res.json(strip(m));
    });
    r.get("/me/messages/:id/attachments", (req, res) => {
      const m = findMsg(req, res);
      if (m) res.json({ value: m.attachments.map(({ contentBytes, ...rest }: Obj) => rest) });
    });
    r.get("/me/messages/:id/attachments/:aid", (req, res) => {
      const m = findMsg(req, res);
      if (!m) return;
      const a = m.attachments.find((x: Obj) => x.id === req.params.aid);
      if (!a) return gerr(res, 404, "ErrorItemNotFound", "attachment not found");
      res.json(a);
    });
    const newMsg = (req: Request, o: Obj): Obj => {
      const u = U(req);
      const m = {
        id: `msg-${randomUUID()}`,
        conversationId: `conv-${randomUUID()}`,
        parentFolderId: "drafts",
        isDraft: true,
        isRead: true,
        hasAttachments: false,
        importance: "normal",
        flag: { flagStatus: "notFlagged" },
        categories: [],
        from: { emailAddress: { name: u.name, address: u.upn } },
        toRecipients: [],
        ccRecipients: [],
        bccRecipients: [],
        replyTo: [],
        attachments: [],
        receivedDateTime: iso(0),
        webLink: "https://outlook.office.com/mail/drafts/x",
        ...o,
      };
      m.bodyPreview = String(m.body?.content ?? "").slice(0, 120);
      B(req).messages.push(m);
      return m;
    };
    r.post("/me/messages", (req, res) => res.status(201).json(strip(newMsg(req, req.body))));
    r.post("/me/sendMail", (req, res) => {
      if (!req.body?.message?.toRecipients?.length) return gerr(res, 400, "ErrorInvalidRecipients", "At least one recipient is required");
      B(req).sent.push(req.body.message);
      res.status(202).end();
    });
    r.post("/me/messages/:id/send", (req, res) => {
      const m = findMsg(req, res);
      if (!m) return;
      m.isDraft = false;
      m.parentFolderId = "sentitems";
      B(req).sent.push(m);
      res.status(202).end();
    });
    for (const action of ["reply", "replyAll", "forward"]) {
      r.post(`/me/messages/:id/${action}`, (req, res) => {
        const m = findMsg(req, res);
        if (!m) return;
        B(req).sent.push({ action, of: m.id, ...req.body });
        res.status(202).end();
      });
    }
    for (const [action, prefix] of [["createReply", "RE: "], ["createReplyAll", "RE: "], ["createForward", "FW: "]] as const) {
      r.post(`/me/messages/:id/${action}`, (req, res) => {
        const m = findMsg(req, res);
        if (!m) return;
        const d = newMsg(req, {
          subject: prefix + m.subject,
          conversationId: m.conversationId,
          toRecipients: req.body?.toRecipients ?? [m.from],
          body: { contentType: "text", content: `${req.body?.comment ?? ""}\n\n> ${m.body.content}` },
        });
        res.status(201).json(strip(d));
      });
    }
    r.patch("/me/messages/:id", (req, res) => {
      const m = findMsg(req, res);
      if (!m) return;
      Object.assign(m, req.body);
      res.json(strip(m));
    });
    r.post("/me/messages/:id/move", (req, res) => {
      const m = findMsg(req, res);
      if (!m) return;
      m.parentFolderId = req.body.destinationId;
      res.status(201).json(strip(m));
    });

    // ---------------------------------------------------------- calendar
    const calView = (req: Request, res: Response) => {
      const { startDateTime, endDateTime } = req.query as Record<string, string>;
      if (!startDateTime || !endDateTime) return gerr(res, 400, "ErrorInvalidParameter", "startDateTime and endDateTime are required");
      const s = new Date(startDateTime).getTime();
      const e = new Date(endDateTime).getTime();
      const items = B(req)
        .events.filter((ev) => {
          const es = new Date(ev.start.dateTime + "Z").getTime();
          return es >= s && es < e;
        })
        .sort((a, b) => a.start.dateTime.localeCompare(b.start.dateTime));
      page(req, res, items, true);
    };
    r.get("/me/calendarView", calView);
    r.get("/me/calendars/:cid/calendarView", calView);
    r.get("/me/calendars", (req, res) =>
      res.json({ value: [{ id: "cal-1", name: "Calendar", owner: { address: U(req).upn }, canEdit: true, isDefaultCalendar: true }] }),
    );
    const findEvt = (req: Request, res: Response) => {
      const ev = B(req).events.find((x) => x.id === req.params.id);
      if (!ev) gerr(res, 404, "ErrorItemNotFound", "The specified object was not found in the store.");
      return ev;
    };
    r.get("/me/events/:id", (req, res) => {
      const ev = findEvt(req, res);
      if (ev) res.json(ev);
    });
    r.post(["/me/events", "/me/calendars/:cid/events"], (req, res) => {
      const ev = {
        id: `evt-${randomUUID()}`,
        isOrganizer: true,
        organizer: { emailAddress: { name: U(req).name, address: U(req).upn } },
        responseStatus: { response: "organizer" },
        type: "singleInstance",
        webLink: "https://outlook.office.com/calendar/item/new",
        attendees: [],
        ...req.body,
        onlineMeeting: req.body.isOnlineMeeting ? { joinUrl: "https://teams.microsoft.com/l/meetup-join/new" } : undefined,
      };
      B(req).events.push(ev);
      res.status(201).json(ev);
    });
    r.patch("/me/events/:id", (req, res) => {
      const ev = findEvt(req, res);
      if (!ev) return;
      Object.assign(ev, req.body);
      res.json(ev);
    });
    r.delete("/me/events/:id", (req, res) => {
      const b = B(req);
      const i = b.events.findIndex((x) => x.id === req.params.id);
      if (i < 0) return gerr(res, 404, "ErrorItemNotFound", "not found");
      b.events.splice(i, 1);
      res.status(204).end();
    });
    for (const action of ["accept", "tentativelyAccept", "decline", "cancel"]) {
      r.post(`/me/events/:id/${action}`, (req, res) => {
        const ev = findEvt(req, res);
        if (!ev) return;
        if (action === "cancel") {
          if (!ev.isOrganizer) return gerr(res, 400, "ErrorAccessDenied", "Only the organizer can cancel");
          ev.isCancelled = true;
        } else ev.responseStatus = { response: action === "accept" ? "accepted" : action === "decline" ? "declined" : "tentativelyAccepted" };
        res.status(202).end();
      });
    }
    r.post("/me/calendar/getSchedule", (req, res) => {
      const { schedules, availabilityViewInterval = 30 } = req.body ?? {};
      if (!Array.isArray(schedules)) return gerr(res, 400, "ErrorInvalidRequest", "schedules required");
      res.json({
        value: schedules.map((s: string) => ({
          scheduleId: s,
          availabilityView: "0022000000".slice(0, Math.max(1, Math.round(300 / availabilityViewInterval))),
          scheduleItems: [{ status: "busy", start: { dateTime: "2026-01-01T10:00:00" }, end: { dateTime: "2026-01-01T11:00:00" }, subject: "Busy" }],
          workingHours: { daysOfWeek: ["monday"], startTime: "08:00:00", endTime: "17:00:00", timeZone: { name: "UTC" } },
        })),
      });
    });
    r.post("/me/findMeetingTimes", (req, res) => {
      res.json({
        emptySuggestionsReason: "",
        meetingTimeSuggestions: [
          {
            confidence: 100,
            suggestionReason: "Suggested because it is one of the nearest times when all attendees are available.",
            meetingTimeSlot: { start: { dateTime: "2026-01-02T15:00:00", timeZone: "UTC" }, end: { dateTime: "2026-01-02T15:30:00", timeZone: "UTC" } },
            attendeeAvailability: (req.body.attendees ?? []).map((a: Obj) => ({ attendee: a, availability: "free" })),
          },
        ],
      });
    });

    // ---------------------------------------------------------- files
    const driveFiles = (req: Request) => B(req).files;
    const childrenOf = (req: Request, path: string) =>
      driveFiles(req).filter((f) => f.parentReference.path === `/drive/root:${path}`);
    const byPath = (req: Request, p: string) => {
      const parts = decodeURIComponent(p).replace(/^\/+|\/+$/g, "").split("/");
      const name = parts.pop();
      const parent = parts.length ? `/${parts.join("/")}` : "";
      return driveFiles(req).find((f) => f.name === name && f.parentReference.path === `/drive/root:${parent}`);
    };
    const pathOf = (f: Obj) => `${f.parentReference.path.replace("/drive/root:", "")}/${f.name}`;
    const itemFromReq = (req: Request): Obj | undefined | "root" => {
      // Express can't express Graph's ':' path syntax as a route; parse manually.
      const p = req.path;
      let m = /^\/(?:me\/drive|drives\/[^/]+)\/root(?::\/(.+?):?)?(\/children|\/content)?$/.exec(p);
      if (m) return m[1] ? byPath(req, m[1]) : "root";
      m = /^\/(?:me\/drive|drives\/[^/]+)\/items\/([^/]+)(\/children|\/content)?$/.exec(p);
      if (m) return driveFiles(req).find((f) => f.id === decodeURIComponent(m![1]));
      m = /^\/shares\/([^/]+)\/driveItem(\/content)?$/.exec(p);
      if (m) {
        const url = Buffer.from(m[1].slice(2).replace(/_/g, "/").replace(/-/g, "+"), "base64").toString();
        return driveFiles(req).find((f) => f.webUrl === url);
      }
      return undefined;
    };
    r.get("/me/drive/recent", (req, res) => res.json({ value: driveFiles(req).filter((f) => f.file).map(strip) }));
    r.get("/me/drive/sharedWithMe", (req, res) =>
      res.json({ value: [{ id: "shared-1", name: "Shared.docx", remoteItem: { id: "shared-1", name: "Shared.docx", size: 10, file: { mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" }, parentReference: { driveId: "drive-other" }, shared: { sharedBy: { user: { displayName: "Bob Builder" } } } } }] }),
    );
    r.use((req, res, next) => {
      if (!/^\/(me\/drive|drives\/[^/]+)\/(root|items)|^\/shares\//.test(req.path)) return next();
      const item = itemFromReq(req);
      const isChildren = /\/children$/.test(req.path);
      const isContent = /\/content$/.test(req.path);
      if (req.method === "PUT" && isContent) {
        const m = /root:\/(.+?):\/content$/.exec(req.path);
        if (!m) return gerr(res, 400, "invalidRequest", "upload requires path");
        const existing = byPath(req, m[1]);
        if (existing && req.query["@microsoft.graph.conflictBehavior"] === "fail") {
          return gerr(res, 409, "nameAlreadyExists", "The specified item name already exists.");
        }
        const parts = decodeURIComponent(m[1]).split("/");
        const name = parts.pop()!;
        const content = Buffer.isBuffer(req.body) ? req.body.toString("utf8") : String(req.body ?? "");
        const f = existing ?? { id: `file-${randomUUID()}`, name, parentReference: { driveId: DRIVE_PREFIX + U(req).oid, path: `/drive/root:${parts.length ? "/" + parts.join("/") : ""}` }, file: { mimeType: "text/plain" } };
        Object.assign(f, { content, size: Buffer.byteLength(content), lastModifiedDateTime: iso(0), webUrl: `https://contoso.sharepoint.com/x/${name}` });
        if (!existing) driveFiles(req).push(f);
        return void res.status(existing ? 200 : 201).json(strip(f));
      }
      if (item === undefined) return gerr(res, 404, "itemNotFound", "The resource could not be found.");
      if (req.method === "POST" && isChildren) {
        const parentPath = item === "root" ? "" : pathOf(item);
        if (childrenOf(req, parentPath).some((c) => c.name === req.body.name)) return gerr(res, 409, "nameAlreadyExists", "exists");
        const f = { id: `folder-${randomUUID()}`, name: req.body.name, folder: { childCount: 0 }, parentReference: { driveId: DRIVE_PREFIX + U(req).oid, path: `/drive/root:${parentPath}` }, webUrl: "https://contoso.sharepoint.com/f", lastModifiedDateTime: iso(0) };
        driveFiles(req).push(f);
        return void res.status(201).json(strip(f));
      }
      if (req.method !== "GET") return gerr(res, 405, "methodNotAllowed", "not supported by mock");
      if (isChildren) return page(req, res, childrenOf(req, item === "root" ? "" : pathOf(item)), true);
      if (item === "root") return void res.json({ id: "root", name: "root", folder: { childCount: 3 }, parentReference: { driveId: DRIVE_PREFIX + U(req).oid } });
      if (isContent) {
        if (!item.file) return gerr(res, 400, "notAFile", "Item is a folder");
        if (req.query.format === "pdf") return gerr(res, 406, "notSupported", "Conversion not supported by mock");
        return void res.type(item.file.mimeType).send(item.content);
      }
      res.json(strip(item));
    });
    r.get("/sites", (req, res) => {
      const q = String(req.query.search ?? "").toLowerCase();
      res.json({ value: SITES.filter((s) => `${s.displayName} ${s.description}`.toLowerCase().includes(q)) });
    });
    r.get("/sites/:id/drives", (req, res) => res.json({ value: [{ id: "drive-finance", name: "Documents", webUrl: "https://contoso.sharepoint.com/sites/finance/Shared Documents", driveType: "documentLibrary" }] }));

    // ---------------------------------------------------------- search
    r.post("/search/query", (req, res) => {
      const rq = req.body?.requests?.[0];
      if (!rq?.entityTypes?.length || !rq.query?.queryString) return gerr(res, 400, "BadRequest", "entityTypes and query are required");
      const q = String(rq.query.queryString).toLowerCase();
      const words = q.split(/\s+/).filter((w) => !w.includes(":"));
      let hits: Obj[] = [];
      if (rq.entityTypes.includes("driveItem")) {
        hits = driveFiles(req)
          .filter((f) => f.file && words.every((w) => `${f.name} ${f.content}`.toLowerCase().includes(w)))
          .map((f) => ({ hitId: f.id, summary: `<c0>${f.name}</c0> <ddd/>`, resource: strip(f) }));
      } else if (rq.entityTypes.includes("chatMessage")) {
        hits = B(req)
          .chats.flatMap((c) => c.messages.map((m: Obj) => ({ c, m })))
          .filter(({ m }) => words.every((w) => String(m.body.content).toLowerCase().includes(w)))
          .map(({ c, m }) => ({ hitId: m.id, summary: m.body.content.replace(/<[^>]+>/g, ""), resource: { id: m.id, chatId: c.id, createdDateTime: m.createdDateTime, from: { emailAddress: { name: m.from.user.displayName } }, webLink: c.webUrl } }));
      } else return gerr(res, 400, "BadRequest", `Unsupported entity type in mock: ${rq.entityTypes}`);
      const from = rq.from ?? 0;
      const size = rq.size ?? 25;
      res.json({ value: [{ searchTerms: words, hitsContainers: [{ hits: hits.slice(from, from + size), total: hits.length, moreResultsAvailable: from + size < hits.length }] }] });
    });

    // ---------------------------------------------------------- teams
    r.get("/me/joinedTeams", (_req, res) => res.json({ value: TEAMS }));
    r.get("/teams/:tid/channels", (req, res) => {
      if (!TEAMS.some((t) => t.id === req.params.tid)) return gerr(res, 404, "NotFound", "team not found");
      res.json({ value: CHANNELS.map(({ messages, ...c }) => c) });
    });
    const channel = (req: Request, res: Response) => {
      const c = CHANNELS.find((x) => x.id === req.params.cid);
      if (!c) gerr(res, 404, "NotFound", "channel not found");
      return c;
    };
    r.get("/teams/:tid/channels/:cid/messages", (req, res) => {
      const c = channel(req, res);
      if (c) page(req, res, c.messages.map((m: Obj) => (req.query.$expand === "replies" ? m : { ...m, replies: undefined })));
    });
    r.post("/teams/:tid/channels/:cid/messages", (req, res) => {
      const c = channel(req, res);
      if (!c) return;
      const m = { id: `chm-${randomUUID()}`, messageType: "message", createdDateTime: iso(0), from: { user: { displayName: U(req).name } }, replies: [], webUrl: "https://teams.microsoft.com/l/message/x", ...req.body };
      c.messages.push(m);
      res.status(201).json(m);
    });
    r.post("/teams/:tid/channels/:cid/messages/:mid/replies", (req, res) => {
      const c = channel(req, res);
      if (!c) return;
      const parent = c.messages.find((m: Obj) => m.id === req.params.mid);
      if (!parent) return gerr(res, 404, "NotFound", "message not found");
      const m = { id: `chm-${randomUUID()}`, replyToId: parent.id, createdDateTime: iso(0), from: { user: { displayName: U(req).name } }, ...req.body };
      parent.replies.push(m);
      res.status(201).json(m);
    });
    r.get("/me/chats", (req, res) =>
      page(
        req,
        res,
        B(req).chats.map(({ messages, ...c }) => ({
          ...c,
          lastMessagePreview: { ...messages[messages.length - 1], createdDateTime: messages[messages.length - 1].createdDateTime },
        })),
      ),
    );
    r.get("/me/chats/:cid/messages", (req, res) => {
      const c = B(req).chats.find((x) => x.id === req.params.cid);
      if (!c) return gerr(res, 404, "NotFound", "chat not found");
      page(req, res, [...c.messages].reverse());
    });
    r.post("/chats/:cid/messages", (req, res) => {
      const c = B(req).chats.find((x) => x.id === req.params.cid);
      if (!c) return gerr(res, 404, "NotFound", "chat not found");
      const m = { id: `cm-${randomUUID()}`, messageType: "message", createdDateTime: iso(0), from: { user: { displayName: U(req).name } }, webUrl: c.webUrl, ...req.body };
      c.messages.push(m);
      res.status(201).json(m);
    });

    r.use((req, res) => gerr(res, 400, "BadRequest", `Mock Graph does not implement ${req.method} ${req.path}`));
    return r;
  }
}

function gerr(res: Response, status: number, code: string, message: string) {
  res.status(status).json({ error: { code, message, innerError: { "request-id": randomUUID(), date: new Date().toISOString() } } });
}

/** Remove mock-only fields. */
function strip(o: Obj): Obj {
  const { content, messages, attachments, ...rest } = o;
  return rest;
}

function pick(o: Obj, select: string): Obj {
  const s = strip(o);
  if (!select) return s;
  const keys = select.split(",").map((k) => k.trim());
  return Object.fromEntries(Object.entries(s).filter(([k]) => keys.includes(k) || k.startsWith("@odata")));
}
