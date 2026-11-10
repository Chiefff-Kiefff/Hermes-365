import { createHash, randomBytes } from "node:crypto";
import { afterAll, beforeAll, describe, expect, it } from "vitest";
import { startEnv, CLIENT_ID, CLIENT_SECRET, REDIRECT, type Env } from "./helpers.js";
import { TENANT_ID } from "../testenv/mock/entra.js";
import { allTools } from "../src/tools/index.js";

let env: Env;
beforeAll(async () => {
  env = await startEnv();
});
afterAll(async () => {
  await env?.close();
});

const rpc = (token: string | undefined, body: unknown) =>
  fetch(`${env.hermesUrl}/mcp`, {
    method: "POST",
    headers: {
      "content-type": "application/json",
      accept: "application/json, text/event-stream",
      ...(token ? { authorization: `Bearer ${token}` } : {}),
    },
    body: JSON.stringify(body),
  });

const initMsg = {
  jsonrpc: "2.0",
  id: 1,
  method: "initialize",
  params: { protocolVersion: "2025-06-18", capabilities: {}, clientInfo: { name: "t", version: "1" } },
};

describe("discovery & health", () => {
  it("serves health", async () => {
    const r = await fetch(`${env.hermesUrl}/healthz`);
    expect(r.status).toBe(200);
  });

  it("serves RFC 9728 protected resource metadata", async () => {
    for (const p of ["/.well-known/oauth-protected-resource/mcp", "/.well-known/oauth-protected-resource"]) {
      const r = await fetch(env.hermesUrl + p);
      const j: any = await r.json();
      expect(j.resource).toBe(`${env.hermesUrl}/mcp`);
      expect(j.authorization_servers).toEqual([`${env.mockUrl}/${TENANT_ID}/v2.0`]);
      expect(j.scopes_supported).toContain(`api://${CLIENT_ID}/access_as_user`);
    }
  });

  it("authorization server metadata resolves from the advertised issuer", async () => {
    const r = await fetch(`${env.mockUrl}/${TENANT_ID}/v2.0/.well-known/openid-configuration`);
    const j: any = await r.json();
    expect(j.issuer).toBe(`${env.mockUrl}/${TENANT_ID}/v2.0`);
  });
});

describe("authentication", () => {
  it("returns 401 + WWW-Authenticate without a token", async () => {
    const r = await rpc(undefined, initMsg);
    expect(r.status).toBe(401);
    const h = r.headers.get("www-authenticate")!;
    expect(h).toContain(`resource_metadata="${env.hermesUrl}/.well-known/oauth-protected-resource/mcp"`);
    expect(h).toContain(`scope="api://${CLIENT_ID}/access_as_user"`);
  });

  it("rejects garbage tokens", async () => {
    const r = await rpc("not-a-jwt", initMsg);
    expect(r.status).toBe(401);
    expect(r.headers.get("www-authenticate")).toContain('error="invalid_token"');
  });

  it("rejects tokens from tenants that are not allowed", async () => {
    const r = await rpc(await env.token("eve@fabrikam.test"), initMsg);
    expect(r.status).toBe(401);
    expect(((await r.json()) as any).error_description).toMatch(/not allowed/);
  });

  it("rejects app-only tokens", async () => {
    const r = await rpc(await env.appOnlyToken(), initMsg);
    expect(r.status).toBe(401);
    expect(((await r.json()) as any).error_description).toMatch(/App-only/);
  });

  it("rejects a token signed by a different key", async () => {
    const good = await env.token("alice@contoso.test");
    const [h, p] = good.split(".");
    const forged = `${h}.${p}.${randomBytes(256).toString("base64url")}`;
    expect((await rpc(forged, initMsg)).status).toBe(401);
  });

  it("returns 403 insufficient_scope when the scope is missing", async () => {
    const r = await rpc(await env.token("alice@contoso.test", "other_scope"), initMsg);
    expect(r.status).toBe(403);
    expect(r.headers.get("www-authenticate")).toContain('error="insufficient_scope"');
  });

  it("GET /mcp is 405 for a stateless server", async () => {
    const r = await fetch(`${env.hermesUrl}/mcp`, { headers: { authorization: `Bearer ${await env.token("alice@contoso.test")}` } });
    expect(r.status).toBe(405);
  });

  it("maps missing admin consent (OBO AADSTS65001) to 403, not a re-auth loop", async () => {
    const r = await rpc(await env.token("nora@contoso.test"), {
      jsonrpc: "2.0",
      id: 2,
      method: "tools/call",
      params: { name: "get_me", arguments: {} },
    });
    expect(r.status).toBe(403);
    expect(((await r.json()) as any).error_description).toMatch(/consent/);
  });
});

describe("full OAuth authorization-code flow (as Bifrost performs it)", () => {
  it("gets a token via Entra authorize/token with PKCE + offline_access and calls a tool", async () => {
    const verifier = randomBytes(32).toString("base64url");
    const challenge = createHash("sha256").update(verifier).digest("base64url");
    const scope = `api://${CLIENT_ID}/access_as_user offline_access`;
    const auth = new URL(`${env.mockUrl}/${TENANT_ID}/oauth2/v2.0/authorize`);
    Object.entries({
      client_id: CLIENT_ID,
      response_type: "code",
      redirect_uri: REDIRECT,
      scope,
      state: "xyz",
      code_challenge: challenge,
      code_challenge_method: "S256",
      mock_user: "bob@contoso.test",
    }).forEach(([k, v]) => auth.searchParams.set(k, v));
    const r1 = await fetch(auth, { redirect: "manual" });
    expect(r1.status).toBe(302);
    const loc = new URL(r1.headers.get("location")!);
    expect(loc.searchParams.get("state")).toBe("xyz");

    const tokenRes = await fetch(`${env.mockUrl}/${TENANT_ID}/oauth2/v2.0/token`, {
      method: "POST",
      headers: { "content-type": "application/x-www-form-urlencoded" },
      body: new URLSearchParams({
        grant_type: "authorization_code",
        client_id: CLIENT_ID,
        client_secret: CLIENT_SECRET,
        code: loc.searchParams.get("code")!,
        redirect_uri: REDIRECT,
        code_verifier: verifier,
      }),
    });
    const tok: any = await tokenRes.json();
    expect(tok.refresh_token).toBeTruthy();

    const c = await env.client(tok.access_token);
    const me = await env.call(c, "get_me");
    expect(me.email).toBe("bob@contoso.test");

    // Refresh works and the new access token is accepted too.
    const refreshed: any = await (
      await fetch(`${env.mockUrl}/${TENANT_ID}/oauth2/v2.0/token`, {
        method: "POST",
        headers: { "content-type": "application/x-www-form-urlencoded" },
        body: new URLSearchParams({
          grant_type: "refresh_token",
          client_id: CLIENT_ID,
          client_secret: CLIENT_SECRET,
          refresh_token: tok.refresh_token,
        }),
      })
    ).json();
    const c2 = await env.client(refreshed.access_token);
    expect((await env.call(c2, "get_me")).email).toBe("bob@contoso.test");
  });
});

describe("MCP tools", () => {
  let alice: Awaited<ReturnType<Env["client"]>>;
  beforeAll(async () => {
    alice = await env.client(await env.token("alice@contoso.test"));
  });

  it("lists every tool with annotations", async () => {
    const { tools } = await alice.listTools();
    expect(tools.map((t) => t.name).sort()).toEqual(allTools.map((t) => t.name).sort());
    const send = tools.find((t) => t.name === "outlook_send_mail")!;
    expect(send.annotations?.readOnlyHint).toBe(false);
    expect(tools.find((t) => t.name === "outlook_email_search")!.annotations?.readOnlyHint).toBe(true);
    expect(tools.find((t) => t.name === "outlook_delete_event")!.annotations?.destructiveHint).toBe(true);
  });

  it("per-user isolation: each user sees only their own data", async () => {
    const bob = await env.client(await env.token("bob@contoso.test"));
    const a = await env.call(alice, "get_me");
    const b = await env.call(bob, "get_me");
    expect(a.email).toBe("alice@contoso.test");
    expect(b.email).toBe("bob@contoso.test");
    const am = await env.call(alice, "outlook_email_search", {});
    const bm = await env.call(bob, "outlook_email_search", {});
    expect(am.messages[0].id).not.toBe(bm.messages[0].id);
    expect(am.messages[0].to).toContain("Alice Admin <alice@contoso.test>");
  });

  it("mail: search, read, thread, attachment, folders", async () => {
    const list = await env.call(alice, "outlook_email_search", { top: 2 });
    expect(list.messages).toHaveLength(2);
    expect(list.nextCursor).toBeTruthy();
    const next = await env.call(alice, "outlook_email_search", { cursor: list.nextCursor });
    expect(next.messages.length).toBeGreaterThan(0);

    const found = await env.call(alice, "outlook_email_search", { query: "budget" });
    expect(found.messages.map((m: any) => m.subject)).toContain("Q3 budget review");

    const unreadFromBob = await env.call(alice, "outlook_email_search", { from: "bob@contoso.test", unreadOnly: true });
    expect(unreadFromBob.messages.every((m: any) => m.isRead === false)).toBe(true);

    const msg = found.messages.find((m: any) => m.subject === "Q3 budget review");
    const full = await env.call(alice, "outlook_get_message", { id: msg.id });
    expect(full.body).toMatch(/marketing line items/);
    expect(full.attachments[0].name).toBe("budget.csv");

    const att = await env.call(alice, "outlook_get_attachment", { messageId: msg.id, attachmentId: "att-1" });
    expect(att.content).toMatch(/marketing,12000/);

    const thread = await env.call(alice, "outlook_get_thread", { conversationId: msg.conversationId });
    expect(thread.messages).toHaveLength(2);

    const archive = await env.call(alice, "outlook_email_search", { folder: "archive" });
    expect(archive.messages[0].subject).toMatch(/kickoff/);

    const folders = await env.call(alice, "outlook_list_folders", {});
    expect(folders.folders.find((f: any) => f.id === "inbox").totalItemCount).toBeGreaterThan(0);
  });

  it("mail: draft, send, reply, forward, update, move", async () => {
    const draft = await env.call(alice, "outlook_create_draft", { to: ["bob@contoso.test"], subject: "Hi", body: "Hello" });
    expect(draft.status).toBe("draft created");
    expect((await env.call(alice, "outlook_send_mail", { draftId: draft.id })).status).toBe("sent");
    expect((await env.call(alice, "outlook_send_mail", { to: ["bob@contoso.test"], subject: "Direct", body: "x" })).status).toBe("sent");
    const bad = await env.call(alice, "outlook_send_mail", { subject: "no recipients" });
    expect(bad.isError).toBe(true);

    const { messages } = await env.call(alice, "outlook_email_search", { query: "lunch" });
    const id = messages[0].id;
    expect((await env.call(alice, "outlook_reply", { messageId: id, comment: "Sure!" })).status).toBe("draft created");
    expect((await env.call(alice, "outlook_reply", { messageId: id, comment: "Sure!", send: true })).status).toBe("sent");
    expect((await env.call(alice, "outlook_forward", { messageId: id, to: ["bob@contoso.test"], send: true })).status).toBe("sent");
    const upd = await env.call(alice, "outlook_update_message", { id, isRead: false, flag: "flagged" });
    expect(upd.flag).toBe("flagged");
    expect((await env.call(alice, "outlook_move_message", { id, destinationFolder: "archive" })).status).toBe("moved");

    const state: any = await (await fetch(`${env.mockUrl}/_mock/state`)).json();
    const aliceOid = state.users.find((u: any) => u.upn === "alice@contoso.test").oid;
    expect(state.sent[aliceOid].length).toBeGreaterThanOrEqual(4);
  });

  it("calendar: search, get, create, update, respond, availability, meeting times, delete", async () => {
    const cal = await env.call(alice, "outlook_calendar_search", {});
    expect(cal.events.map((e: any) => e.subject)).toEqual(["Weekly sync", "Budget planning"]);
    const filtered = await env.call(alice, "outlook_calendar_search", { query: "budget" });
    expect(filtered.events).toHaveLength(1);
    const ev = await env.call(alice, "outlook_get_event", { id: cal.events[0].id });
    expect(ev.body).toMatch(/Agenda/);
    expect((await env.call(alice, "outlook_respond_to_event", { id: ev.id, response: "accept" })).status).toBe("accept");

    const created = await env.call(alice, "outlook_create_event", {
      subject: "Hermes demo",
      start: "2030-01-01T10:00:00",
      end: "2030-01-01T10:30:00",
      timeZone: "Central Standard Time",
      attendees: ["bob@contoso.test"],
      isOnlineMeeting: true,
    });
    expect(created.subject).toBe("Hermes demo");
    expect(created.onlineMeetingUrl).toBeTruthy();
    const upd = await env.call(alice, "outlook_update_event", { id: created.id, subject: "Hermes demo v2" });
    expect(upd.subject).toBe("Hermes demo v2");
    expect((await env.call(alice, "outlook_delete_event", { id: created.id, comment: "sorry" })).status).toBe("cancelled");

    const avail = await env.call(alice, "find_meeting_availability", {
      emails: ["alice@contoso.test", "bob@contoso.test"],
      start: "2030-01-01T09:00:00",
      end: "2030-01-01T14:00:00",
    });
    expect(avail.schedules).toHaveLength(2);
    const times = await env.call(alice, "find_meeting_times", {
      attendees: ["bob@contoso.test"],
      start: "2030-01-01T09:00:00",
      end: "2030-01-03T17:00:00",
    });
    expect(times.suggestions[0].confidence).toBe(100);
    expect((await env.call(alice, "outlook_list_calendars", {})).calendars[0].isDefault).toBe(true);
  });

  it("files: list, read by path/id/url, search, recent, shared, upload, folder, sites", async () => {
    const root = await env.call(alice, "files_list", {});
    expect(root.items.map((i: any) => i.name)).toContain("Documents");
    const docs = await env.call(alice, "files_list", { path: "Documents" });
    expect(docs.items.map((i: any) => i.name).sort()).toEqual(["Plan.md", "notes.txt"]);
    const byPath = await env.call(alice, "files_read", { path: "Documents/Plan.md" });
    expect(byPath.content).toMatch(/Register Entra app/);
    const byId = await env.call(alice, "files_read", { driveId: docs.items[0].driveId, itemId: "file-notes" });
    expect(byId.content).toMatch(/budget approved/);
    const byUrl = await env.call(alice, "files_read", { url: byPath.webUrl });
    expect(byUrl.name).toBe("Plan.md");
    const folder = await env.call(alice, "files_read", { path: "Documents" });
    expect(folder.note).toMatch(/folder/);
    const missing = await env.call(alice, "files_read", { path: "nope.txt" });
    expect(missing.isError).toBe(true);
    expect(missing.text).toMatch(/404/);

    const s = await env.call(alice, "files_search", { query: "budget" });
    expect(s.files[0].name).toBe("notes.txt");
    expect((await env.call(alice, "files_recent", {})).files.length).toBeGreaterThan(0);
    expect((await env.call(alice, "files_shared_with_me", {})).files[0].sharedBy).toBe("Bob Builder");

    const up = await env.call(alice, "files_upload_text", { path: "Notes/summary.md", content: "# Summary" });
    expect(up.name).toBe("summary.md");
    const conflict = await env.call(alice, "files_upload_text", { path: "Notes/summary.md", content: "again" });
    expect(conflict.isError).toBe(true);
    const replaced = await env.call(alice, "files_upload_text", { path: "Notes/summary.md", content: "v2", conflictBehavior: "replace" });
    expect(replaced.size).toBe(2);
    expect((await env.call(alice, "files_read", { path: "Notes/summary.md" })).content).toBe("v2");
    expect((await env.call(alice, "files_create_folder", { name: "Reports" })).type).toBe("folder");

    const sites = await env.call(alice, "sharepoint_search_sites", { query: "finance" });
    expect(sites.sites[0].name).toBe("Finance");
    const drives = await env.call(alice, "sharepoint_list_drives", { siteId: sites.sites[0].id });
    expect(drives.drives[0].driveId).toBe("drive-finance");
  });

  it("teams: teams, channels, messages, chats, search, send", async () => {
    const teams = await env.call(alice, "teams_list_teams");
    const ch = await env.call(alice, "teams_list_channels", { teamId: teams.teams[0].id });
    const msgs = await env.call(alice, "teams_list_channel_messages", {
      teamId: teams.teams[0].id,
      channelId: ch.channels[0].id,
      includeReplies: true,
    });
    expect(msgs.messages[0].text).toBe("Welcome to the Hermes project!");
    expect(msgs.messages[0].replies[0].text).toBe("Thanks!");
    const chats = await env.call(alice, "teams_list_chats");
    expect(chats.chats[0].members).toContain("Bob Builder");
    const cm = await env.call(alice, "teams_list_chat_messages", { chatId: chats.chats[0].id });
    expect(cm.messages[0].text).toBe("Yes, reviewing now.");
    expect(cm.messages[1].text).toBe("Did you see the budget email?");
    const found = await env.call(alice, "teams_search_messages", { query: "budget" });
    expect(found.messages[0].chatId).toBe(chats.chats[0].id);
    expect((await env.call(alice, "teams_send_chat_message", { chatId: chats.chats[0].id, content: "hi" })).status).toBe("sent");
    const post = await env.call(alice, "teams_send_channel_message", {
      teamId: teams.teams[0].id,
      channelId: ch.channels[0].id,
      content: "Status update",
      subject: "Update",
    });
    expect(post.status).toBe("posted");
    const reply = await env.call(alice, "teams_send_channel_message", {
      teamId: teams.teams[0].id,
      channelId: ch.channels[0].id,
      replyToMessageId: "chm-1",
      content: "reply",
    });
    expect(reply.status).toBe("posted");
  });

  it("people: search, user lookup with manager/reports, throttling retry", async () => {
    const p = await env.call(alice, "search_people", { query: "bob" });
    expect(p.people[0].email).toBe("bob@contoso.test");
    const u = await env.call(alice, "get_user", { user: "bob@contoso.test", includeManager: true, includeDirectReports: true });
    expect(u.manager.email).toBe("alice@contoso.test");
    expect(u.directReports).toHaveLength(1);
    // First call is throttled with 429 + Retry-After; the client must retry transparently.
    const t = await env.call(alice, "search_people", { query: "throttle" });
    expect(t.people.length).toBeGreaterThan(0);
  });

  it("caches the OBO token per inbound token", async () => {
    const before = env.mock.entra.events.filter((e) => e.type === "obo").length;
    const c = await env.client(await env.token("bob@contoso.test"));
    await env.call(c, "get_me");
    await env.call(c, "get_me");
    await env.call(c, "outlook_list_folders");
    const after = env.mock.entra.events.filter((e) => e.type === "obo").length;
    expect(after - before).toBe(1);
  });
});

describe("read-only mode", () => {
  it("hides write tools", async () => {
    const ro = await startEnv({ HERMES_TOOL_MODE: "readonly", HERMES_DISABLED_TOOLS: "files_recent" });
    try {
      const c = await ro.client(await ro.token("alice@contoso.test"));
      const { tools } = await c.listTools();
      const names = tools.map((t) => t.name);
      expect(names).not.toContain("outlook_send_mail");
      expect(names).not.toContain("files_recent");
      expect(names).toContain("outlook_email_search");
      expect(tools.every((t) => t.annotations?.readOnlyHint === true)).toBe(true);
    } finally {
      await ro.close();
    }
  });
});

describe("session revocation", () => {
  it("drops the cached Graph token on 401, then requires re-authentication", async () => {
    const token = await env.token("bob@contoso.test");
    const c = await env.client(token);
    expect((await env.call(c, "get_me")).email).toBe("bob@contoso.test"); // OBO token now cached
    await new Promise((r) => setTimeout(r, 1100));
    await fetch(`${env.mockUrl}/_mock/revoke`, {
      method: "POST",
      headers: { "content-type": "application/json" },
      body: JSON.stringify({ user: "bob@contoso.test" }),
    });
    // Cached Graph token is rejected -> Hermes invalidates and re-exchanges -> OBO refuses.
    const r = await env.call(c, "get_me");
    expect(r.isError).toBe(true);
    expect(r.text).toMatch(/AADSTS50173[\s\S]*re-authenticate/);
    // Next request: the pre-flight exchange fails at the HTTP layer with 401 invalid_token,
    // which tells the gateway to refresh / re-prompt the user.
    const raw = await rpc(token, { jsonrpc: "2.0", id: 9, method: "tools/call", params: { name: "get_me", arguments: {} } });
    expect(raw.status).toBe(401);
    expect(raw.headers.get("www-authenticate")).toContain('error="invalid_token"');
    // A freshly issued token (new sign-in) works again.
    await new Promise((r) => setTimeout(r, 1100));
    const c2 = await env.client(await env.token("bob@contoso.test"));
    expect((await env.call(c2, "get_me")).email).toBe("bob@contoso.test");
  });
});
