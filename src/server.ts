import express, { type NextFunction, type Request, type Response } from "express";
import { StreamableHTTPServerTransport } from "@modelcontextprotocol/sdk/server/streamableHttp.js";
import type { Logger } from "pino";
import { clientScope, type Config } from "./config.js";
import { AuthError, TokenValidator, type UserContext } from "./auth/token.js";
import { OboClient, OboError } from "./auth/obo.js";
import { GraphClient } from "./graph/client.js";
import { buildMcpServer, SERVER_NAME, SERVER_VERSION } from "./mcp.js";
import { enabledTools } from "./tools/index.js";

export interface AppDeps {
  cfg: Config;
  log: Logger;
  validator?: TokenValidator;
  obo?: OboClient;
  fetchImpl?: typeof fetch;
}

declare module "express-serve-static-core" {
  interface Request {
    user?: UserContext;
  }
}

export function createApp({ cfg, log, validator, obo, fetchImpl }: AppDeps) {
  const tokens = validator ?? new TokenValidator(cfg);
  const oboClient = obo ?? new OboClient(cfg, log, fetchImpl);
  const app = express();
  app.disable("x-powered-by");
  if (cfg.trustProxy) {
    const tp = cfg.trustProxy;
    app.set("trust proxy", tp === "true" ? true : /^\d+$/.test(tp) ? Number(tp) : tp);
  }

  const prmPath = `/.well-known/oauth-protected-resource${cfg.mcpPath}`;
  const prmUrl = `${cfg.publicBaseUrl}${prmPath}`;
  const scope = clientScope(cfg);

  const challenge = (res: Response, err: AuthError | OboError | null, description?: string) => {
    const parts = [`Bearer resource_metadata="${prmUrl}"`, `scope="${scope}"`];
    if (err instanceof AuthError) {
      parts.push(`error="${err.code}"`);
      description ??= err.message;
    } else if (err instanceof OboError) {
      parts.push(`error="${err.requiresReauth ? "invalid_token" : "insufficient_scope"}"`);
      description ??= err.message;
    }
    if (description) parts.push(`error_description="${description.replace(/["\\\r\n]/g, " ").slice(0, 300)}"`);
    res.setHeader("WWW-Authenticate", parts.join(", "));
  };

  // -------------------------------------------------------------- metadata & health
  const prm = {
    resource: cfg.resourceUrl,
    authorization_servers: [cfg.entra.issuerForMetadata],
    scopes_supported: [scope, "offline_access"],
    bearer_methods_supported: ["header"],
    resource_name: "Hermes 365 (Microsoft 365 MCP)",
    resource_documentation: `${cfg.publicBaseUrl}/`,
  };
  app.get([prmPath, "/.well-known/oauth-protected-resource"], (_req, res) => {
    res.setHeader("Cache-Control", "public, max-age=3600");
    res.json(prm);
  });

  app.get("/healthz", (_req, res) => {
    res.json({ status: "ok", name: SERVER_NAME, version: SERVER_VERSION });
  });

  app.get("/", (_req, res) => {
    res.json({
      name: SERVER_NAME,
      version: SERVER_VERSION,
      mcp_endpoint: cfg.resourceUrl,
      transport: "streamable-http (stateless)",
      protected_resource_metadata: prmUrl,
      oauth: {
        authorization_server: cfg.entra.issuerForMetadata,
        authorize_url: `${cfg.entra.authorityHost}/${cfg.entra.tenantId}/oauth2/v2.0/authorize`,
        token_url: `${cfg.entra.authorityHost}/${cfg.entra.tenantId}/oauth2/v2.0/token`,
        scopes: [scope, "offline_access"],
      },
      tool_mode: cfg.tools.mode,
      tools: enabledTools(cfg).map((t) => t.name),
    });
  });

  // -------------------------------------------------------------- auth
  const authenticate = async (req: Request, res: Response, next: NextFunction) => {
    const header = req.headers.authorization ?? "";
    const m = /^Bearer\s+(.+)$/i.exec(header);
    if (!m) {
      challenge(res, null);
      res.status(401).json({ error: "unauthorized", error_description: "Bearer token required" });
      return;
    }
    try {
      req.user = await tokens.validate(m[1].trim());
      next();
    } catch (err) {
      if (err instanceof AuthError) {
        log.info({ code: err.code, msg: err.message, ip: req.ip }, "rejected access token");
        challenge(res, err);
        res.status(err.status).json({ error: err.code, error_description: err.message });
        return;
      }
      next(err);
    }
  };

  // -------------------------------------------------------------- MCP endpoint
  app.post(cfg.mcpPath, express.json({ limit: "8mb" }), authenticate, async (req, res, next) => {
    const user = req.user!;
    const messages = Array.isArray(req.body) ? req.body : [req.body];

    // Exchange the token before running tools so token/consent problems surface as
    // HTTP 401/403 (which the gateway turns into a re-auth prompt) instead of tool errors.
    if (messages.some((msg: any) => msg?.method === "tools/call")) {
      try {
        await oboClient.getGraphToken(user);
      } catch (err) {
        if (err instanceof OboError) {
          const status = err.requiresReauth ? 401 : err.status === 503 ? 503 : 403;
          if (status !== 503) challenge(res, err);
          res.status(status).json({ error: err.entraError, error_description: err.message });
          return;
        }
        return next(err);
      }
    }

    const graph = new GraphClient(cfg, () => oboClient.getGraphToken(user), log, fetchImpl, () => oboClient.invalidate(user));
    const server = buildMcpServer(cfg, user, graph, log);
    const transport = new StreamableHTTPServerTransport({ sessionIdGenerator: undefined, enableJsonResponse: true });
    res.on("close", () => {
      transport.close().catch(() => {});
      server.close().catch(() => {});
    });
    try {
      await server.connect(transport);
      await transport.handleRequest(req, res, req.body);
    } catch (err) {
      next(err);
    }
  });

  // Stateless server: no standalone SSE stream and no sessions to delete.
  const notAllowed = (_req: Request, res: Response) => {
    res.setHeader("Allow", "POST");
    res.status(405).json({ jsonrpc: "2.0", error: { code: -32000, message: "Method not allowed" }, id: null });
  };
  app.get(cfg.mcpPath, authenticate, notAllowed);
  app.delete(cfg.mcpPath, authenticate, notAllowed);

  app.use((err: any, _req: Request, res: Response, _next: NextFunction) => {
    if (err?.type === "entity.parse.failed") {
      res.status(400).json({ jsonrpc: "2.0", error: { code: -32700, message: "Parse error" }, id: null });
      return;
    }
    log.error({ err }, "unhandled error");
    if (!res.headersSent) {
      res.status(500).json({ jsonrpc: "2.0", error: { code: -32603, message: "Internal server error" }, id: null });
    }
  });

  return app;
}
