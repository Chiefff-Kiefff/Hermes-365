import { z } from "zod";
import { defineTool, type ToolDef } from "./types.js";
import { compact, searchString, seg, top } from "./util.js";

const USER_SELECT =
  "id,displayName,mail,userPrincipalName,jobTitle,department,officeLocation,businessPhones,mobilePhone,companyName,preferredLanguage";

const shapeUser = (u: any) =>
  compact({
    id: u.id,
    name: u.displayName,
    email: u.mail ?? u.userPrincipalName,
    upn: u.userPrincipalName,
    jobTitle: u.jobTitle,
    department: u.department,
    office: u.officeLocation,
    phones: [...(u.businessPhones ?? []), u.mobilePhone].filter(Boolean),
    company: u.companyName,
  });

export const peopleTools: ToolDef<any>[] = [
  defineTool({
    name: "get_me",
    title: "Who am I",
    description: "Get the signed-in user's Microsoft 365 profile (name, email, title, department, mailbox time zone).",
    write: false,
    input: {},
    async handler(_a, { graph, user }) {
      const me = await graph.get("/me", { $select: USER_SELECT });
      let mailbox: any;
      try {
        mailbox = await graph.get("/me/mailboxSettings", { $select: "timeZone,workingHours,language" });
      } catch {
        /* mailbox settings need MailboxSettings.Read; optional */
      }
      return compact({
        ...shapeUser(me),
        tenantId: user.tenantId,
        timeZone: mailbox?.timeZone,
        workingHours: mailbox?.workingHours
          ? `${mailbox.workingHours.daysOfWeek?.join(",")} ${mailbox.workingHours.startTime}-${mailbox.workingHours.endTime}`
          : undefined,
      });
    },
  }),

  defineTool({
    name: "search_people",
    title: "Find people",
    description:
      "Find people relevant to the user (colleagues, frequent contacts) by name or email fragment. Use this to resolve names to email addresses.",
    write: false,
    input: { query: z.string().min(1), top: top(10, 50) },
    async handler(a, { graph }) {
      const page = await graph.get("/me/people", {
        $search: `"${searchString(a.query)}"`,
        $top: a.top,
        $select: "id,displayName,scoredEmailAddresses,jobTitle,department,officeLocation,personType,userPrincipalName",
      });
      return {
        people: page.value.map((p: any) =>
          compact({
            name: p.displayName,
            email: p.scoredEmailAddresses?.[0]?.address ?? p.userPrincipalName,
            jobTitle: p.jobTitle,
            department: p.department,
            office: p.officeLocation,
            kind: p.personType?.subclass,
          }),
        ),
      };
    },
  }),

  defineTool({
    name: "get_user",
    title: "Look up a user",
    description: "Get a user's directory profile by email/UPN or id, optionally including their manager and direct reports.",
    write: false,
    input: {
      user: z.string().describe("Email, UPN, or object id"),
      includeManager: z.boolean().default(false),
      includeDirectReports: z.boolean().default(false),
    },
    async handler(a, { graph }) {
      const base = `/users/${seg(a.user)}`;
      const u = await graph.get(base, { $select: USER_SELECT });
      const out: Record<string, unknown> = shapeUser(u);
      if (a.includeManager) {
        try {
          out.manager = shapeUser(await graph.get(`${base}/manager`, { $select: USER_SELECT }));
        } catch {
          out.manager = null;
        }
      }
      if (a.includeDirectReports) {
        const r = await graph.get(`${base}/directReports`, { $select: USER_SELECT });
        out.directReports = r.value.map(shapeUser);
      }
      return out;
    },
  }),
];
