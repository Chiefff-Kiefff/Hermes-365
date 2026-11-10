/**
 * Mock Microsoft 365 (Entra ID + Graph) for the Hermes 365 test environment.
 *
 *   Entra:  {MOCK_BASE_URL}/{tenant}/oauth2/v2.0/{authorize,token}, /{tenant}/v2.0/.well-known/openid-configuration
 *   Graph:  {MOCK_BASE_URL}/graph/v1.0/...
 *   Admin:  GET /_mock/state, POST /_mock/reset, POST /_mock/token (mint a Hermes access token for a user)
 */
import express from "express";
import { MockEntra, USERS, type MockApp } from "./entra.js";
import { MockGraph } from "./graph.js";

export async function createMock(opts: { baseUrl: string; apps: MockApp[]; accessTokenTtlSec?: number }) {
  const entra = await new MockEntra(opts).init();
  const graph = new MockGraph(entra, opts.baseUrl);
  const app = express();
  app.disable("x-powered-by");
  app.get("/healthz", (_req, res) => res.json({ status: "ok", mock: true }));
  app.get("/_mock/state", (_req, res) =>
    res.json({
      users: USERS,
      entraEvents: entra.events,
      graphCalls: graph.calls,
      sent: Object.fromEntries([...graph.boxes].map(([oid, b]) => [oid, b.sent])),
    }),
  );
  app.post("/_mock/reset", (_req, res) => {
    graph.reset();
    entra.events.length = 0;
    res.json({ ok: true });
  });
  app.post("/_mock/revoke", express.json(), (req, res) => {
    const u = USERS.find((x) => x.upn === req.body?.user || x.oid === req.body?.user);
    if (!u) return void res.status(404).json({ error: "unknown user" });
    entra.revoke(u.oid);
    res.json({ ok: true, oid: u.oid });
  });
  // Convenience for scripted tests: mint a token as if the user signed in to `client` for `scope`.
  app.post("/_mock/token", express.json(), async (req, res) => {
    const { user, scope, appOnly } = req.body ?? {};
    const target = opts.apps[0];
    if (appOnly) return void res.json({ access_token: await entra.mintAppOnlyToken(target.clientId) });
    const u = USERS.find((x) => x.upn === user || x.oid === user);
    if (!u) return void res.status(404).json({ error: "unknown user" });
    const scp = String(scope ?? target.exposedScopes[0]).split(" ");
    res.json({ access_token: await entra.mintAccessToken(u, target.clientId, scp, target.clientId) });
  });
  app.use("/graph/v1.0", graph.router());
  app.use("/", entra.router());
  return { app, entra, graph };
}

const isMain = import.meta.url === `file://${process.argv[1]}` || process.argv[1]?.endsWith("mock/index.ts");
if (isMain) {
  const port = Number(process.env.PORT ?? 9000);
  const baseUrl = (process.env.MOCK_BASE_URL ?? `http://localhost:${port}`).replace(/\/+$/, "");
  const clientId = process.env.HERMES_CLIENT_ID ?? "00000000-0000-4000-8000-00000000c1d0";
  const apps: MockApp[] = [
    {
      clientId,
      clientSecret: process.env.HERMES_CLIENT_SECRET ?? "mock-secret",
      appIdUri: process.env.HERMES_APP_ID_URI ?? `api://${clientId}`,
      exposedScopes: ["access_as_user"],
      redirectUris: (process.env.MOCK_REDIRECT_URIS ?? "http://localhost:8080/api/oauth/callback")
        .split(",")
        .map((s) => s.trim())
        .filter(Boolean),
    },
  ];
  const { app } = await createMock({ baseUrl, apps, accessTokenTtlSec: Number(process.env.MOCK_TOKEN_TTL ?? 3600) });
  app.listen(port, "0.0.0.0", () => {
    console.log(`mock-m365 listening on :${port} (base ${baseUrl}); redirect URIs: ${apps[0].redirectUris.join(", ")}`);
  });
}
