import type { AddressInfo } from "node:net";
import { createServer, type Server } from "node:http";
import { pino } from "pino";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StreamableHTTPClientTransport } from "@modelcontextprotocol/sdk/client/streamableHttp.js";
import { createMock } from "../testenv/mock/index.js";
import { TENANT_ID } from "../testenv/mock/entra.js";
import { loadConfig, type Config } from "../src/config.js";
import { createApp } from "../src/server.js";

export const CLIENT_ID = "00000000-0000-4000-8000-00000000c1d0";
export const CLIENT_SECRET = "test-secret";
export const REDIRECT = "http://bifrost.test/api/oauth/callback";

const listen = (handler: any): Promise<{ server: Server; url: string }> =>
  new Promise((resolve) => {
    const server = createServer(handler).listen(0, "127.0.0.1", () => {
      const { port } = server.address() as AddressInfo;
      resolve({ server, url: `http://127.0.0.1:${port}` });
    });
  });

export interface Env {
  mockUrl: string;
  hermesUrl: string;
  cfg: Config;
  mock: Awaited<ReturnType<typeof createMock>>;
  token(user: string, scope?: string): Promise<string>;
  appOnlyToken(): Promise<string>;
  client(token: string): Promise<Client>;
  call(client: Client, name: string, args?: Record<string, unknown>): Promise<any>;
  close(): Promise<void>;
}

export async function startEnv(overrides: Record<string, string> = {}): Promise<Env> {
  // Reserve a port for the mock first so its base URL (issuer) is known.
  const placeholder = await listen((_req: any, res: any) => res.end());
  const mockPort = (placeholder.server.address() as AddressInfo).port;
  await new Promise((r) => placeholder.server.close(r));
  const mockUrl = `http://127.0.0.1:${mockPort}`;

  const mock = await createMock({
    baseUrl: mockUrl,
    apps: [
      {
        clientId: CLIENT_ID,
        clientSecret: CLIENT_SECRET,
        appIdUri: `api://${CLIENT_ID}`,
        exposedScopes: ["access_as_user"],
        redirectUris: [REDIRECT],
      },
    ],
  });
  const mockServer: Server = await new Promise((resolve) => {
    const s = mock.app.listen(mockPort, "127.0.0.1", () => resolve(s));
  });

  const placeholder2 = await listen((_req: any, res: any) => res.end());
  const hermesPort = (placeholder2.server.address() as AddressInfo).port;
  await new Promise((r) => placeholder2.server.close(r));
  const hermesUrl = `http://127.0.0.1:${hermesPort}`;

  const cfg = loadConfig({
    PUBLIC_BASE_URL: hermesUrl,
    ENTRA_TENANT_ID: TENANT_ID,
    ENTRA_CLIENT_ID: CLIENT_ID,
    ENTRA_CLIENT_SECRET: CLIENT_SECRET,
    ENTRA_AUTHORITY_HOST: mockUrl,
    GRAPH_BASE_URL: `${mockUrl}/graph/v1.0`,
    LOG_LEVEL: "silent",
    ...overrides,
  });
  const log = pino({ level: "silent" });
  const app = createApp({ cfg, log });
  const hermesServer: Server = await new Promise((resolve) => {
    const s = app.listen(hermesPort, "127.0.0.1", () => resolve(s));
  });

  const clients: Client[] = [];
  return {
    mockUrl,
    hermesUrl,
    cfg,
    mock,
    async token(user, scope = "access_as_user") {
      const r = await fetch(`${mockUrl}/_mock/token`, {
        method: "POST",
        headers: { "content-type": "application/json" },
        body: JSON.stringify({ user, scope }),
      });
      return ((await r.json()) as any).access_token;
    },
    async appOnlyToken() {
      const r = await fetch(`${mockUrl}/_mock/token`, {
        method: "POST",
        headers: { "content-type": "application/json" },
        body: JSON.stringify({ appOnly: true }),
      });
      return ((await r.json()) as any).access_token;
    },
    async client(token) {
      const c = new Client({ name: "hermes-test", version: "1.0.0" });
      const t = new StreamableHTTPClientTransport(new URL(`${hermesUrl}${cfg.mcpPath}`), {
        requestInit: { headers: { authorization: `Bearer ${token}` } },
      });
      await c.connect(t);
      clients.push(c);
      return c;
    },
    async call(client, name, args = {}) {
      const r: any = await client.callTool({ name, arguments: args });
      const text = r.content?.[0]?.text ?? "";
      if (r.isError) return { isError: true, text };
      return JSON.parse(text);
    },
    async close() {
      await Promise.all(clients.map((c) => c.close().catch(() => {})));
      await new Promise((r) => hermesServer.close(r));
      hermesServer.closeAllConnections?.();
      await new Promise((r) => mockServer.close(r));
      mockServer.closeAllConnections?.();
    },
  };
}
