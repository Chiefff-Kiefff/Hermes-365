import { z } from "zod";
import { defineTool, type ToolDef } from "./types.js";
import { compact, cursor, emailList, fmtAddr, isoDateTime, nextCursor, seg, top, truncate } from "./util.js";

const EVENT_SELECT =
  "id,subject,start,end,isAllDay,location,organizer,attendees,isOnlineMeeting,onlineMeeting,showAs,responseStatus,isCancelled,isOrganizer,webLink,bodyPreview,recurrence,seriesMasterId,type,categories,sensitivity";

const timeZone = z
  .string()
  .default("UTC")
  .describe('IANA or Windows time zone for input/output times, e.g. "America/Chicago" or "Central Standard Time"');

const tzHeader = (tz: string) => ({ Prefer: `outlook.timezone="${tz.replace(/"/g, "")}", outlook.body-content-type="text"` });

export function shapeEvent(e: any) {
  return compact({
    id: e.id,
    subject: e.subject,
    start: e.start?.dateTime,
    end: e.end?.dateTime,
    timeZone: e.start?.timeZone,
    allDay: e.isAllDay || undefined,
    location: e.location?.displayName,
    organizer: fmtAddr(e.organizer),
    isOrganizer: e.isOrganizer || undefined,
    attendees: (e.attendees ?? []).map((x: any) =>
      compact({ who: fmtAddr(x), type: x.type, response: x.status?.response !== "none" ? x.status?.response : undefined }),
    ),
    myResponse: e.responseStatus?.response,
    showAs: e.showAs,
    onlineMeetingUrl: e.onlineMeeting?.joinUrl,
    cancelled: e.isCancelled || undefined,
    recurring: e.type && e.type !== "singleInstance" ? e.type : undefined,
    categories: e.categories,
    preview: e.bodyPreview,
    webLink: e.webLink,
  });
}

const attendees = (req?: string[], opt?: string[]) => [
  ...(req ?? []).map((address) => ({ emailAddress: { address }, type: "required" })),
  ...(opt ?? []).map((address) => ({ emailAddress: { address }, type: "optional" })),
];

const dt = (dateTime: string, tz: string) => ({ dateTime: dateTime.replace(/Z$/, ""), timeZone: /Z$/.test(dateTime) ? "UTC" : tz });

export const calendarTools: ToolDef<any>[] = [
  defineTool({
    name: "outlook_calendar_search",
    title: "Search calendar",
    description:
      "List calendar events (expanding recurring meetings) between start and end, optionally filtered by text in subject, " +
      "location, organizer or attendees. Defaults to the next 7 days.",
    write: false,
    input: {
      start: isoDateTime("Range start").optional(),
      end: isoDateTime("Range end").optional(),
      query: z.string().optional().describe("Case-insensitive text to match in subject/location/organizer/attendees"),
      calendarId: z.string().optional().describe("Calendar id (default: primary calendar)"),
      timeZone,
      top: top(50, 250),
      cursor,
    },
    async handler(a, { graph }) {
      const headers = tzHeader(a.timeZone);
      let page: any;
      if (a.cursor) {
        page = await graph.get(a.cursor, undefined, headers);
      } else {
        const start = a.start ? new Date(a.start) : new Date();
        const end = a.end ? new Date(a.end) : new Date(start.getTime() + 7 * 864e5);
        const base = a.calendarId ? `/me/calendars/${seg(a.calendarId)}/calendarView` : "/me/calendarView";
        page = await graph.get(
          base,
          {
            startDateTime: start.toISOString(),
            endDateTime: end.toISOString(),
            $select: EVENT_SELECT,
            $orderby: "start/dateTime",
            $top: a.query ? 250 : a.top,
          },
          headers,
        );
      }
      let events = page.value.map(shapeEvent);
      if (a.query) {
        const q = a.query.toLowerCase();
        events = events.filter((e: any) => JSON.stringify([e.subject, e.location, e.organizer, e.attendees]).toLowerCase().includes(q));
      }
      return { events: events.slice(0, a.top), nextCursor: nextCursor(page) };
    },
  }),

  defineTool({
    name: "outlook_get_event",
    title: "Read calendar event",
    description: "Get a calendar event by id including its full description.",
    write: false,
    input: { id: z.string(), timeZone },
    async handler(a, { graph, cfg }) {
      const e = await graph.get(`/me/events/${seg(a.id)}`, { $select: `${EVENT_SELECT},body` }, tzHeader(a.timeZone));
      return { ...shapeEvent(e), preview: undefined, body: truncate(e.body?.content, cfg.tools.maxContentChars) };
    },
  }),

  defineTool({
    name: "outlook_list_calendars",
    title: "List calendars",
    description: "List the calendars the user can access (own, shared, and group calendars).",
    write: false,
    input: { top: top(50, 100) },
    async handler(a, { graph }) {
      const page = await graph.get("/me/calendars", { $top: a.top, $select: "id,name,owner,canEdit,isDefaultCalendar,color" });
      return {
        calendars: page.value.map((c: any) =>
          compact({ id: c.id, name: c.name, owner: c.owner?.address, canEdit: c.canEdit, isDefault: c.isDefaultCalendar || undefined }),
        ),
      };
    },
  }),

  defineTool({
    name: "find_meeting_availability",
    title: "Check free/busy",
    description:
      "Get free/busy availability for people (and rooms) over a time window. availabilityView uses one digit per interval: " +
      "0=free 1=tentative 2=busy 3=out of office 4=working elsewhere.",
    write: false,
    input: {
      emails: emailList("People or room mailboxes to check (include the user's own address to compare)").min(1).max(20),
      start: isoDateTime("Window start"),
      end: isoDateTime("Window end"),
      intervalMinutes: z.number().int().min(5).max(1440).default(30),
      timeZone,
    },
    async handler(a, { graph }) {
      const res = await graph.post(
        "/me/calendar/getSchedule",
        {
          schedules: a.emails,
          startTime: dt(a.start, a.timeZone),
          endTime: dt(a.end, a.timeZone),
          availabilityViewInterval: a.intervalMinutes,
        },
        tzHeader(a.timeZone),
      );
      return {
        timeZone: a.timeZone,
        intervalMinutes: a.intervalMinutes,
        schedules: res.value.map((s: any) =>
          compact({
            email: s.scheduleId,
            availabilityView: s.availabilityView,
            error: s.error?.message,
            busy: (s.scheduleItems ?? []).map((i: any) =>
              compact({ status: i.status, start: i.start?.dateTime, end: i.end?.dateTime, subject: i.subject, location: i.location }),
            ),
            workingHours: s.workingHours
              ? `${s.workingHours.daysOfWeek?.join(",")} ${s.workingHours.startTime}-${s.workingHours.endTime} ${s.workingHours.timeZone?.name}`
              : undefined,
          }),
        ),
      };
    },
  }),

  defineTool({
    name: "find_meeting_times",
    title: "Suggest meeting times",
    description: "Suggest meeting times when the user and the given attendees are available.",
    write: false,
    input: {
      attendees: emailList("Required attendees").min(1).max(20),
      durationMinutes: z.number().int().min(5).max(1440).default(30),
      start: isoDateTime("Earliest start"),
      end: isoDateTime("Latest end"),
      maxCandidates: z.number().int().min(1).max(20).default(5),
      workHoursOnly: z.boolean().default(true),
      timeZone,
    },
    async handler(a, { graph }) {
      const res = await graph.post(
        "/me/findMeetingTimes",
        {
          attendees: a.attendees.map((address) => ({ emailAddress: { address }, type: "required" })),
          timeConstraint: {
            activityDomain: a.workHoursOnly ? "work" : "unrestricted",
            timeSlots: [{ start: dt(a.start, a.timeZone), end: dt(a.end, a.timeZone) }],
          },
          meetingDuration: `PT${a.durationMinutes}M`,
          maxCandidates: a.maxCandidates,
          returnSuggestionReasons: true,
        },
        tzHeader(a.timeZone),
      );
      return {
        emptySuggestionsReason: res.emptySuggestionsReason || undefined,
        suggestions: (res.meetingTimeSuggestions ?? []).map((s: any) =>
          compact({
            start: s.meetingTimeSlot?.start?.dateTime,
            end: s.meetingTimeSlot?.end?.dateTime,
            confidence: s.confidence,
            reason: s.suggestionReason,
            attendeeAvailability: (s.attendeeAvailability ?? []).map((x: any) => `${x.attendee?.emailAddress?.address}: ${x.availability}`),
          }),
        ),
      };
    },
  }),

  // ---------------------------------------------------------------- write tools
  defineTool({
    name: "outlook_create_event",
    title: "Create calendar event",
    description: "Create a calendar event / meeting. Invitations are sent to attendees automatically.",
    write: true,
    input: {
      subject: z.string(),
      start: isoDateTime("Start"),
      end: isoDateTime("End"),
      timeZone,
      attendees: emailList("Required attendees").optional(),
      optionalAttendees: emailList("Optional attendees").optional(),
      location: z.string().optional(),
      body: z.string().optional().describe("Description (plain text)"),
      isOnlineMeeting: z.boolean().default(false).describe("Create a Teams meeting link"),
      isAllDay: z.boolean().optional(),
      showAs: z.enum(["free", "tentative", "busy", "oof", "workingElsewhere"]).optional(),
      reminderMinutesBeforeStart: z.number().int().min(0).optional(),
      calendarId: z.string().optional(),
    },
    async handler(a, { graph }) {
      const path = a.calendarId ? `/me/calendars/${seg(a.calendarId)}/events` : "/me/events";
      const e = await graph.post(
        path,
        compact({
          subject: a.subject,
          start: dt(a.start, a.timeZone),
          end: dt(a.end, a.timeZone),
          attendees: attendees(a.attendees, a.optionalAttendees),
          location: a.location ? { displayName: a.location } : undefined,
          body: a.body ? { contentType: "text", content: a.body } : undefined,
          isOnlineMeeting: a.isOnlineMeeting || undefined,
          onlineMeetingProvider: a.isOnlineMeeting ? "teamsForBusiness" : undefined,
          isAllDay: a.isAllDay,
          showAs: a.showAs,
          reminderMinutesBeforeStart: a.reminderMinutesBeforeStart,
          isReminderOn: a.reminderMinutesBeforeStart !== undefined ? true : undefined,
        }),
        tzHeader(a.timeZone),
      );
      return shapeEvent(e);
    },
  }),

  defineTool({
    name: "outlook_update_event",
    title: "Update calendar event",
    description: "Update fields of an existing event. Attendee lists, when given, replace the existing ones.",
    write: true,
    idempotent: true,
    input: {
      id: z.string(),
      subject: z.string().optional(),
      start: isoDateTime("New start").optional(),
      end: isoDateTime("New end").optional(),
      timeZone,
      attendees: emailList("Required attendees (replaces list)").optional(),
      optionalAttendees: emailList("Optional attendees (replaces list)").optional(),
      location: z.string().optional(),
      body: z.string().optional(),
      showAs: z.enum(["free", "tentative", "busy", "oof", "workingElsewhere"]).optional(),
    },
    async handler(a, { graph }) {
      const patch: Record<string, unknown> = compact({
        subject: a.subject,
        start: a.start ? dt(a.start, a.timeZone) : undefined,
        end: a.end ? dt(a.end, a.timeZone) : undefined,
        location: a.location !== undefined ? { displayName: a.location } : undefined,
        body: a.body !== undefined ? { contentType: "text", content: a.body } : undefined,
        showAs: a.showAs,
      });
      if (a.attendees || a.optionalAttendees) patch.attendees = attendees(a.attendees, a.optionalAttendees);
      const e = await graph.request({ method: "PATCH", path: `/me/events/${seg(a.id)}`, body: patch, headers: tzHeader(a.timeZone) });
      return shapeEvent(e);
    },
  }),

  defineTool({
    name: "outlook_respond_to_event",
    title: "Respond to meeting",
    description: "Accept, tentatively accept, or decline a meeting invitation.",
    write: true,
    input: {
      id: z.string(),
      response: z.enum(["accept", "tentativelyAccept", "decline"]),
      comment: z.string().optional(),
      sendResponse: z.boolean().default(true),
    },
    async handler(a, { graph }) {
      await graph.post(`/me/events/${seg(a.id)}/${a.response}`, compact({ comment: a.comment, sendResponse: a.sendResponse }));
      return { status: a.response, id: a.id };
    },
  }),

  defineTool({
    name: "outlook_delete_event",
    title: "Cancel / delete event",
    description:
      "Cancel a meeting you organize (attendees are notified, with optional comment) or delete an event from your calendar.",
    write: true,
    destructive: true,
    input: { id: z.string(), comment: z.string().optional().describe("Cancellation message to attendees") },
    async handler(a, { graph }) {
      const e = await graph.get(`/me/events/${seg(a.id)}`, { $select: "isOrganizer,attendees" });
      if (e.isOrganizer && (e.attendees ?? []).length > 0) {
        await graph.post(`/me/events/${seg(a.id)}/cancel`, compact({ comment: a.comment }));
        return { status: "cancelled", id: a.id };
      }
      await graph.delete(`/me/events/${seg(a.id)}`);
      return { status: "deleted", id: a.id };
    },
  }),
];
