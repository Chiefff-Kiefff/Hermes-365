/**
 * End-to-end test: real Bifrost gateway  ->  Hermes 365  ->  mock Entra ID / mock Graph.
 *
 * Simulates exactly what happens in production:
 *   1. Bifrost admin verifies the per_user_oauth MCP server (one-time admin sign-in).
 *   2. An agent connects to Bifrost's /mcp gateway with its own identity.
 *   3. The first Hermes tool call returns an auth link; the user signs in to Entra.
 *   4. Later calls run under that user's own Microsoft 365 identity (On-Behalf-Of).
 *
 * Run: docker compose --profile test run --rm tester
 */
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StreamableHTTPClientTransport } from "@modelcontextprotocol/sdk/client/streamableHttp.js";

const BIFROST = process.env.BIFROST_URL ?? "http://bifrost:8080";
const MOCK = process.env.MOCK_URL ?? "http://mock-m365:9000";
const HERMES = process.env.HERMES_URL ?? "http://hermes:8081";
const ADMIN = "Basic " + Buffer.from(`${process.env.BIFROST_ADMIN_USERNAME ?? "admin"}:${process.env.BIFROST_ADMIN_PASSWORD ?? ""}`).toString("base64");
const SERVER = "hermes365";
const RUN = Date.now().toString(36);

let passed = 0;
let failed = 0;
const results: string[] = [];
async function step(name: string, fn: () => Promise<void>) {
  const t = Date.now();
  try {
    await fn();
    passed++;
    results.push(`  PASS  ${name} (${Date.now() - t}ms)`);
    console.log(`PASS  ${name}`);
  } catch (e) {
    failed++;
    results.push(`  FAIL  ${name}: ${(e as Error).message}`);
    console.log(`FAIL  ${name}\n      ${(e as Error).stack ?? e}`);
  }
}
function assert(cond: unknown, msg: string): asserts cond {
  if (!cond) throw new Error(msg);
}
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

async function api(path: string, init: RequestInit = {}) {
  const res = await fetch(BIFROST + path, { ...init, headers: { authorization: ADMIN, "content-type": "application/json", ...(init.headers ?? {}) } });
  const text = await res.text();
  let body: any = text;
  try {
    body = JSON.parse(text);
  } catch {}
  if (!res.ok) throw new Error(`${init.method ?? "GET"} ${path} -> ${res.status}: ${text.slice(0, 400)}`);
  return body;
}

async function waitFor(url: string, label: string, tries = 60) {
  for (let i = 0; i < tries; i++) {
    try {
      const r = await fetch(url);
      if (r.status < 500) return;
    } catch {}
    await sleep(1000);
  }
  throw new Error(`${label} did not come up at ${url}`);
}

/** Act as the user's browser on the Entra sign-in page: follow authorize -> redirect -> Bifrost callback. */
async function signInAs(authorizeUrl: string, user: string) {
  const u = new URL(authorizeUrl);
  assert(!u.searchParams.has("resource"), "authorize URL must not carry a resource parameter (Entra rejects it)");
  u.searchParams.set("mock_user", user); // mock Entra: skip the user-picker page
  const r1 = await fetch(u, { redirect: "manual" });
  assert(r1.status === 302, `Entra authorize returned ${r1.status}: ${await r1.text()}`);
  const callback = r1.headers.get("location")!;
  assert(callback.startsWith(`${BIFROST}/api/oauth/callback`), `unexpected redirect ${callback}`);
  const r2 = await fetch(callback, { redirect: "manual" });
  assert(r2.status < 400, `Bifrost callback returned ${r2.status}: ${(await r2.text()).slice(0, 300)}`);
}

async function mcpClient(sessionId: string) {
  const c = new Client({ name: `e2e-${sessionId}`, version: "1.0.0" });
  await c.connect(new StreamableHTTPClientTransport(new URL(`${BIFROST}/mcp`), { requestInit: { headers: { "x-bf-mcp-session-id": sessionId } } }));
  return c;
}

const text = (r: any) => (r?.content ?? []).map((c: any) => c.text ?? "").join("\n");

async function completeUserAuth(c: Client, tool: string, user: string) {
  const r: any = await c.callTool({ name: tool, arguments: {} });
  const t = text(r);
  const m = /(https?:\/\/\S+\/workspace\/mcp-sessions\/auth\?flow=([\w-]+)(?:#t=([\w.\-~%]+))?)/.exec(t);
  assert(m, `expected an auth-required link, got: ${t.slice(0, 400)}`);
  const [, , flowId, tempToken] = m;
  assert(tempToken, "expected a temp-token fragment on the flow URL (mcp_enable_temp_token_auth)");
  // What the Bifrost consent page does when the user clicks "Authenticate":
  const start = await fetch(`${BIFROST}/api/oauth/per-user/flows/${flowId}/start`, { headers: { "X-Bifrost-Temp-Token": decodeURIComponent(tempToken) } });
  const sj: any = await start.json();
  assert(start.ok && sj.authorize_url, `flow start failed: ${start.status} ${JSON.stringify(sj)}`);
  await signInAs(sj.authorize_url, user);
  return t;
}

async function callJson(c: Client, name: string, args: Record<string, unknown> = {}) {
  const r: any = await c.callTool({ name, arguments: args });
  const t = text(r);
  assert(!r.isError, `${name} returned error: ${t.slice(0, 400)}`);
  try {
    return JSON.parse(t);
  } catch {
    throw new Error(`${name} returned non-JSON: ${t.slice(0, 400)}`);
  }
}

async function main() {
  console.log(`Bifrost ${BIFROST} | Hermes ${HERMES} | mock ${MOCK}\n`);
  await waitFor(`${MOCK}/healthz`, "mock-m365");
  await waitFor(`${HERMES}/healthz`, "hermes");
  await waitFor(`${BIFROST}/health`, "bifrost");
  await fetch(`${MOCK}/_mock/reset`, { method: "POST" });

  let clientId = "";

  await step("Hermes advertises RFC 9728 metadata pointing at Entra", async () => {
    const r = await fetch(`${HERMES}/mcp`, { method: "POST" });
    assert(r.status === 401, `expected 401, got ${r.status}`);
    assert(/resource_metadata=/.test(r.headers.get("www-authenticate") ?? ""), "missing resource_metadata challenge");
    const prm: any = await (await fetch(`${HERMES}/.well-known/oauth-protected-resource/mcp`)).json();
    assert(prm.resource === `${HERMES}/mcp`, `resource ${prm.resource}`);
    const as: any = await (await fetch(`${prm.authorization_servers[0]}/.well-known/openid-configuration`)).json();
    assert(as.issuer === prm.authorization_servers[0], "issuer mismatch between PRM and AS metadata");
  });

  await step("Bifrost loaded Hermes as a per_user_oauth MCP server", async () => {
    const list = await api("/api/mcp/clients");
    const c = list.clients.find((x: any) => x.config.name === SERVER);
    assert(c, "hermes365 client not found");
    assert(c.config.auth_type === "per_user_oauth", `auth_type ${c.config.auth_type}`);
    clientId = c.config.client_id;
    console.log(`      client ${clientId} state=${c.state}`);
  });

  await step("Admin one-time verification (Entra sign-in -> tool discovery)", async () => {
    const list = await api("/api/mcp/clients");
    const c = list.clients.find((x: any) => x.config.client_id === clientId);
    if (c.state !== "pending_verification" && c.tools.length > 0) {
      console.log("      already verified (persistent state); skipping");
      return;
    }
    const v = await api(`/api/mcp/client/${clientId}/initiate-verification`, { method: "POST" });
    const au = new URL(v.authorize_url);
    assert(au.searchParams.get("code_challenge_method") === "S256", "PKCE S256 expected");
    assert(/offline_access/.test(au.searchParams.get("scope") ?? ""), "offline_access scope expected");
    await signInAs(v.authorize_url, "alice@contoso.test");
    let status = "";
    for (let i = 0; i < 20 && status !== "authorized"; i++) {
      status = (await api(v.status_url)).status;
      if (status !== "authorized") await sleep(500);
    }
    assert(status === "authorized", `oauth status ${status}`);
    await api(v.complete_url, { method: "POST" });
  });

  let toolNames: string[] = [];
  await step("Bifrost discovered the Hermes tool catalog", async () => {
    let c: any;
    for (let i = 0; i < 20; i++) {
      c = (await api("/api/mcp/clients")).clients.find((x: any) => x.config.client_id === clientId);
      if (c.tools?.length) break;
      await sleep(500);
    }
    toolNames = c.tools.map((t: any) => t.name);
    console.log(`      state=${c.state} tools=${toolNames.length}`);
    assert(toolNames.length >= 30, `expected >=30 tools, got ${toolNames.length}`);
    for (const t of ["get_me", "outlook_email_search", "outlook_calendar_search", "files_search", "teams_list_chats"]) {
      assert(toolNames.some((n) => n.endsWith(t)), `missing tool ${t}`);
    }
  });

  const tool = (t: string) => `${SERVER}-${t}`;
  let bob: Client;

  await step("Agent sees Hermes tools through the Bifrost /mcp gateway", async () => {
    bob = await mcpClient(`e2e-bob-session-${RUN}`);
    const { tools } = await bob.listTools();
    const names = tools.map((t) => t.name);
    assert(names.includes(tool("get_me")), `gateway tools: ${names.slice(0, 10).join(", ")}…`);
  });

  await step("First tool call for a new user returns a per-user sign-in link", async () => {
    const t = await completeUserAuth(bob, tool("get_me"), "bob@contoso.test");
    console.log(`      auth prompt: ${t.split("\n")[0].slice(0, 140)}…`);
  });

  await step("After sign-in, tools run as that user (bob)", async () => {
    const me = await callJson(bob, tool("get_me"));
    assert(me.email === "bob@contoso.test", `get_me returned ${me.email}`);
    const mail = await callJson(bob, tool("outlook_email_search"), { query: "budget" });
    assert(mail.messages.length > 0, "no mail");
    assert(mail.messages[0].to.some((x: string) => x.includes("bob@contoso.test")), "mail is not bob's");
  });

  let alice: Client;
  await step("A second user gets an independent token (alice)", async () => {
    alice = await mcpClient(`e2e-alice-session-${RUN}`);
    await completeUserAuth(alice, tool("get_me"), "alice@contoso.test");
    const me = await callJson(alice, tool("get_me"));
    assert(me.email === "alice@contoso.test", `get_me returned ${me.email}`);
    const meBob = await callJson(bob, tool("get_me"));
    assert(meBob.email === "bob@contoso.test", "bob's session leaked alice's identity");
  });

  await step("Read tools across M365 work through the gateway", async () => {
    const cal = await callJson(bob, tool("outlook_calendar_search"), {});
    assert(cal.events.length === 2, `events ${cal.events.length}`);
    const files = await callJson(bob, tool("files_read"), { path: "Documents/Plan.md" });
    assert(/Connect Bifrost/.test(files.content), "file content");
    const chats = await callJson(bob, tool("teams_list_chats"));
    assert(chats.chats.length === 1, "chats");
    const ppl = await callJson(bob, tool("search_people"), { query: "alice" });
    assert(ppl.people[0].email === "alice@contoso.test", "people");
  });

  await step("Write tools act in the caller's own mailbox", async () => {
    const d = await callJson(bob, tool("outlook_create_draft"), { to: ["alice@contoso.test"], subject: "From Bifrost e2e", body: "hello" });
    await callJson(bob, tool("outlook_send_mail"), { draftId: d.id });
    const state: any = await (await fetch(`${MOCK}/_mock/state`)).json();
    const bobOid = state.users.find((u: any) => u.upn === "bob@contoso.test").oid;
    const aliceOid = state.users.find((u: any) => u.upn === "alice@contoso.test").oid;
    assert(state.sent[bobOid]?.some((m: any) => m.subject === "From Bifrost e2e"), "draft not sent from bob's mailbox");
    assert(!state.sent[aliceOid]?.some((m: any) => m.subject === "From Bifrost e2e"), "sent from wrong mailbox");
  });

  await step("Hermes performed On-Behalf-Of exchanges per user", async () => {
    const state: any = await (await fetch(`${MOCK}/_mock/state`)).json();
    const obo = state.entraEvents.filter((e: any) => e.type === "obo").map((e: any) => e.detail.oid);
    const users = new Set(obo);
    assert(users.size >= 2, `expected OBO for 2 users, got ${users.size}`);
    const upns = new Set(state.graphCalls.map((c: any) => c.upn));
    assert(upns.has("bob@contoso.test") && upns.has("alice@contoso.test"), "Graph not called as both users");
  });

  await step("Bifrost tracks one MCP session token per identity", async () => {
    const s = await api("/api/mcp/sessions");
    const rows = s.sessions ?? s.data ?? s.rows ?? s;
    const json = JSON.stringify(rows);
    assert(json.includes(`e2e-bob-session-${RUN}`) && json.includes(`e2e-alice-session-${RUN}`), `sessions: ${json.slice(0, 500)}`);
  });

  await step("An unknown session gets its own sign-in prompt (no token reuse)", async () => {
    const eve = await mcpClient(`e2e-new-session-${RUN}`);
    const r: any = await eve.callTool({ name: tool("get_me"), arguments: {} });
    assert(/mcp-sessions\/auth\?flow=/.test(text(r)), `expected auth link, got ${text(r).slice(0, 200)}`);
    await eve.close();
  });

  await step("Users from a non-allowed tenant are rejected by Hermes", async () => {
    const tok: any = await (
      await fetch(`${MOCK}/_mock/token`, { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify({ user: "eve@fabrikam.test" }) })
    ).json();
    const r = await fetch(`${HERMES}/mcp`, {
      method: "POST",
      headers: { authorization: `Bearer ${tok.access_token}`, "content-type": "application/json", accept: "application/json, text/event-stream" },
      body: JSON.stringify({ jsonrpc: "2.0", id: 1, method: "tools/list" }),
    });
    assert(r.status === 401, `expected 401, got ${r.status}`);
  });

  await step("Revoked Entra session: Bifrost re-prompts the user, then access resumes", async () => {
    await sleep(1100);
    await fetch(`${MOCK}/_mock/revoke`, { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify({ user: "bob@contoso.test" }) });
    let prompted = "";
    // Hermes: cached Graph token rejected -> re-exchange refused -> next request answers 401 invalid_token.
    // Bifrost: refresh is refused too (refresh token revoked) -> token becomes needs_reauth -> sign-in link.
    for (let i = 0; i < 4 && !prompted; i++) {
      const r: any = await bob.callTool({ name: tool("get_me"), arguments: {} });
      const t = text(r);
      console.log(`      call ${i + 1}: ${t.replace(/\s+/g, " ").slice(0, 110)}`);
      if (/mcp-sessions\/auth\?flow=/.test(t)) prompted = t;
    }
    assert(prompted, "Bifrost never asked bob to sign in again");
    await sleep(1100);
    await completeUserAuth(bob, tool("get_me"), "bob@contoso.test");
    const me = await callJson(bob, tool("get_me"));
    assert(me.email === "bob@contoso.test", "access did not resume after re-auth");
  });

  await bob!?.close().catch(() => {});
  await alice!?.close().catch(() => {});

  console.log(`\n================ Bifrost e2e: ${passed} passed, ${failed} failed ================`);
  console.log(results.join("\n"));
  process.exit(failed ? 1 : 0);
}

main().catch((e) => {
  console.error(e);
  process.exit(1);
});
