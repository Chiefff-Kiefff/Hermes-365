import { readFileSync } from "node:fs";
import { z } from "zod";

const GUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

const csv = (v: string | undefined): string[] =>
  (v ?? "")
    .split(",")
    .map((s) => s.trim())
    .filter(Boolean);

const bool = (v: string | undefined, dflt: boolean): boolean => {
  if (v === undefined || v === "") return dflt;
  return ["1", "true", "yes", "on"].includes(v.toLowerCase());
};

const EnvSchema = z.object({
  PORT: z.coerce.number().int().positive().default(8080),
  HOST: z.string().default("0.0.0.0"),
  PUBLIC_BASE_URL: z.string().url(),
  MCP_PATH: z.string().startsWith("/").default("/mcp"),
  LOG_LEVEL: z.enum(["fatal", "error", "warn", "info", "debug", "trace", "silent"]).default("info"),
  TRUST_PROXY: z.string().optional(),

  ENTRA_TENANT_ID: z.string().min(1),
  ENTRA_CLIENT_ID: z.string().min(1),
  ENTRA_CLIENT_SECRET: z.string().optional(),
  ENTRA_CLIENT_CERT_PATH: z.string().optional(),
  ENTRA_CLIENT_CERT_PRIVATE_KEY: z.string().optional(),
  ENTRA_CLIENT_CERT_THUMBPRINT: z.string().optional(),
  ENTRA_AUTHORITY_HOST: z.string().url().default("https://login.microsoftonline.com"),
  ENTRA_ALLOWED_TENANTS: z.string().optional(),
  ENTRA_AUDIENCES: z.string().optional(),
  ENTRA_REQUIRED_SCOPE: z.string().default("access_as_user"),
  ENTRA_REQUIRED_ROLES: z.string().optional(),
  ENTRA_JWKS_URI: z.string().url().optional(),
  ENTRA_ACCEPT_V1_TOKENS: z.string().optional(),

  GRAPH_BASE_URL: z.string().url().default("https://graph.microsoft.com/v1.0"),
  GRAPH_SCOPE: z.string().default("https://graph.microsoft.com/.default"),
  GRAPH_TIMEOUT_MS: z.coerce.number().int().positive().default(30000),

  HERMES_TOOL_MODE: z.enum(["readwrite", "readonly"]).default("readwrite"),
  HERMES_DISABLED_TOOLS: z.string().optional(),
  HERMES_MAX_CONTENT_CHARS: z.coerce.number().int().positive().default(100_000),
  HERMES_MAX_DOWNLOAD_BYTES: z.coerce.number().int().positive().default(25 * 1024 * 1024),
});

export interface Config {
  port: number;
  host: string;
  publicBaseUrl: string;
  mcpPath: string;
  /** Canonical MCP resource identifier (RFC 9728 `resource`). */
  resourceUrl: string;
  logLevel: string;
  trustProxy: string | undefined;
  entra: {
    tenantId: string;
    multiTenant: boolean;
    clientId: string;
    clientSecret?: string;
    clientCert?: { privateKeyPem: string; thumbprint: string };
    authorityHost: string;
    /** Tenants whose users may call the server. `["*"]` = any. */
    allowedTenants: string[];
    audiences: string[];
    requiredScope: string;
    requiredRoles: string[];
    jwksUri: string;
    acceptV1Tokens: boolean;
    /** Authorization server advertised in protected-resource metadata. */
    issuerForMetadata: string;
  };
  graph: { baseUrl: string; scope: string; timeoutMs: number };
  tools: {
    mode: "readwrite" | "readonly";
    disabled: Set<string>;
    maxContentChars: number;
    maxDownloadBytes: number;
  };
}

export function loadConfig(env: NodeJS.ProcessEnv = process.env): Config {
  const parsed = EnvSchema.safeParse(env);
  if (!parsed.success) {
    const msg = parsed.error.issues.map((i) => `  ${i.path.join(".")}: ${i.message}`).join("\n");
    throw new Error(`Invalid configuration:\n${msg}`);
  }
  const e = parsed.data;

  const publicBaseUrl = e.PUBLIC_BASE_URL.replace(/\/+$/, "");
  const authorityHost = e.ENTRA_AUTHORITY_HOST.replace(/\/+$/, "");
  const tenantId = e.ENTRA_TENANT_ID.trim();
  const multiTenant = !GUID_RE.test(tenantId);
  if (multiTenant && !["organizations", "common"].includes(tenantId.toLowerCase())) {
    throw new Error(
      `ENTRA_TENANT_ID must be a tenant GUID (single-tenant) or "organizations" (multi-tenant); got "${tenantId}"`,
    );
  }

  let allowedTenants = csv(e.ENTRA_ALLOWED_TENANTS).map((t) => t.toLowerCase());
  if (allowedTenants.length === 0) {
    if (multiTenant) {
      throw new Error(
        'ENTRA_ALLOWED_TENANTS is required for a multi-tenant app: list allowed tenant GUIDs, or "*" to allow any tenant',
      );
    }
    allowedTenants = [tenantId.toLowerCase()];
  }
  if (!multiTenant && allowedTenants.some((t) => t !== "*" && t !== tenantId.toLowerCase())) {
    throw new Error("ENTRA_ALLOWED_TENANTS may only contain ENTRA_TENANT_ID for a single-tenant app");
  }

  let clientCert: Config["entra"]["clientCert"];
  const keyPem =
    e.ENTRA_CLIENT_CERT_PRIVATE_KEY ??
    (e.ENTRA_CLIENT_CERT_PATH ? readFileSync(e.ENTRA_CLIENT_CERT_PATH, "utf8") : undefined);
  if (keyPem) {
    if (!e.ENTRA_CLIENT_CERT_THUMBPRINT) {
      throw new Error("ENTRA_CLIENT_CERT_THUMBPRINT is required with a client certificate");
    }
    clientCert = { privateKeyPem: keyPem, thumbprint: e.ENTRA_CLIENT_CERT_THUMBPRINT.replace(/[:\s]/g, "") };
  }
  if (!clientCert && !e.ENTRA_CLIENT_SECRET) {
    throw new Error(
      "Provide ENTRA_CLIENT_SECRET or a client certificate (ENTRA_CLIENT_CERT_PATH + ENTRA_CLIENT_CERT_THUMBPRINT)",
    );
  }

  const audiences = csv(e.ENTRA_AUDIENCES);
  if (audiences.length === 0) audiences.push(e.ENTRA_CLIENT_ID, `api://${e.ENTRA_CLIENT_ID}`);

  const jwksTenant = multiTenant ? "common" : tenantId;
  const mcpPath = e.MCP_PATH.replace(/\/+$/, "") || "/mcp";

  return {
    port: e.PORT,
    host: e.HOST,
    publicBaseUrl,
    mcpPath,
    resourceUrl: `${publicBaseUrl}${mcpPath}`,
    logLevel: e.LOG_LEVEL,
    trustProxy: e.TRUST_PROXY,
    entra: {
      tenantId,
      multiTenant,
      clientId: e.ENTRA_CLIENT_ID,
      clientSecret: e.ENTRA_CLIENT_SECRET,
      clientCert,
      authorityHost,
      allowedTenants,
      audiences,
      requiredScope: e.ENTRA_REQUIRED_SCOPE,
      requiredRoles: csv(e.ENTRA_REQUIRED_ROLES),
      jwksUri: e.ENTRA_JWKS_URI ?? `${authorityHost}/${jwksTenant}/discovery/v2.0/keys`,
      acceptV1Tokens: bool(e.ENTRA_ACCEPT_V1_TOKENS, true),
      issuerForMetadata: `${authorityHost}/${tenantId}/v2.0`,
    },
    graph: {
      baseUrl: e.GRAPH_BASE_URL.replace(/\/+$/, ""),
      scope: e.GRAPH_SCOPE,
      timeoutMs: e.GRAPH_TIMEOUT_MS,
    },
    tools: {
      mode: e.HERMES_TOOL_MODE,
      disabled: new Set(csv(e.HERMES_DISABLED_TOOLS)),
      maxContentChars: e.HERMES_MAX_CONTENT_CHARS,
      maxDownloadBytes: e.HERMES_MAX_DOWNLOAD_BYTES,
    },
  };
}

/** Scope string clients must request from Entra to call Hermes. */
export function clientScope(cfg: Config): string {
  const appIdUri = cfg.entra.audiences.find((a) => a.includes("://")) ?? `api://${cfg.entra.clientId}`;
  return `${appIdUri.replace(/\/+$/, "")}/${cfg.entra.requiredScope}`;
}
