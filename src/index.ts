import { pino } from "pino";
import { clientScope, loadConfig } from "./config.js";
import { createApp } from "./server.js";
import { enabledTools } from "./tools/index.js";

const cfg = loadConfig();
const log = pino({
  level: cfg.logLevel,
  base: { svc: "hermes-365" },
  redact: { paths: ["req.headers.authorization", "assertion", "*.access_token"], remove: true },
});

const app = createApp({ cfg, log });
const server = app.listen(cfg.port, cfg.host, () => {
  log.info(
    {
      listen: `${cfg.host}:${cfg.port}`,
      resource: cfg.resourceUrl,
      tenant: cfg.entra.tenantId,
      multiTenant: cfg.entra.multiTenant,
      scope: clientScope(cfg),
      toolMode: cfg.tools.mode,
      tools: enabledTools(cfg).length,
    },
    "Hermes 365 MCP server listening",
  );
});
server.keepAliveTimeout = 65_000;
server.headersTimeout = 66_000;

const shutdown = (sig: string) => {
  log.info({ sig }, "shutting down");
  server.close(() => process.exit(0));
  setTimeout(() => process.exit(1), 10_000).unref();
};
process.on("SIGTERM", () => shutdown("SIGTERM"));
process.on("SIGINT", () => shutdown("SIGINT"));
