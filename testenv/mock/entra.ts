/**
 * Minimal mock of Microsoft Entra ID (v2.0 endpoints) for local/CI testing.
 *
 * Supports: OIDC discovery, JWKS, authorization code + PKCE (with a user-picker
 * login page), refresh tokens, and the On-Behalf-Of (jwt-bearer) grant.
 * NOT for production use.
 */
import { createHash, randomBytes, randomUUID } from "node:crypto";
import express, { type Router } from "express";
import { exportJWK, generateKeyPair, jwtVerify, SignJWT, createLocalJWKSet, type JWK } from "jose";

export interface MockUser {
  oid: string;
  tid: string;
  upn: string;
  name: string;
  /** Simulate a user/tenant where the app has no Graph consent. */
  noConsent?: boolean;
}

export interface MockApp {
  clientId: string;
  clientSecret: string;
  /** Scopes exposed by this app (e.g. access_as_user). */
  exposedScopes: string[];
  /** App ID URI (api://...). */
  appIdUri: string;
  redirectUris: string[];
}

export const TENANT_ID = "11111111-1111-4111-8111-111111111111";
export const OTHER_TENANT_ID = "22222222-2222-4222-8222-222222222222";

export const USERS: MockUser[] = [
  { oid: "aaaaaaaa-0000-4000-8000-000000000001", tid: TENANT_ID, upn: "alice@contoso.test", name: "Alice Admin" },
  { oid: "aaaaaaaa-0000-4000-8000-000000000002", tid: TENANT_ID, upn: "bob@contoso.test", name: "Bob Builder" },
  { oid: "aaaaaaaa-0000-4000-8000-000000000003", tid: TENANT_ID, upn: "nora@contoso.test", name: "Nora NoConsent", noConsent: true },
  { oid: "bbbbbbbb-0000-4000-8000-000000000001", tid: OTHER_TENANT_ID, upn: "eve@fabrikam.test", name: "Eve Outsider" },
];

export interface EntraOptions {
  /** Public base URL of the mock (issuer prefix), e.g. http://mock-m365:9000 */
  baseUrl: string;
  apps: MockApp[];
  accessTokenTtlSec?: number;
}

interface CodeGrant {
  user: MockUser;
  clientId: string;
  redirectUri: string;
  scope: string;
  challenge?: string;
  method?: string;
  expires: number;
}

export class MockEntra {
  private privateKey!: CryptoKey;
  publicJwk!: JWK;
  private readonly kid = "mock-key-1";
  private readonly codes = new Map<string, CodeGrant>();
  private readonly refreshTokens = new Map<string, { user: MockUser; clientId: string; scope: string }>();
  readonly events: { type: string; detail: Record<string, unknown> }[] = [];
  /** oid -> epoch seconds; tokens issued before this are revoked ("revoke sessions"). */
  private readonly revokedAt = new Map<string, number>();

  constructor(public readonly opts: EntraOptions) {}

  async init() {
    const { privateKey, publicKey } = await generateKeyPair("RS256", { extractable: true });
    this.privateKey = privateKey as CryptoKey;
    this.publicJwk = { ...(await exportJWK(publicKey)), kid: this.kid, alg: "RS256", use: "sig" };
    return this;
  }

  issuer(tid: string) {
    return `${this.opts.baseUrl}/${tid}/v2.0`;
  }

  private findApp(clientId: string) {
    return this.opts.apps.find((a) => a.clientId === clientId);
  }

  private findUser(v: string | undefined) {
    if (!v) return undefined;
    const s = v.toLowerCase();
    return USERS.find((u) => u.upn === s || u.oid === s || u.upn.split("@")[0] === s);
  }

  /** Resolve requested scopes into the API app being targeted. */
  private resolveResource(scope: string): { app?: MockApp; scp: string[]; graph: boolean } {
    const parts = scope.split(/\s+/).filter(Boolean);
    let app: MockApp | undefined;
    const scp: string[] = [];
    let graph = false;
    for (const p of parts) {
      if (["openid", "profile", "email", "offline_access"].includes(p)) continue;
      if (p.startsWith("https://graph.microsoft.com/")) {
        graph = true;
        continue;
      }
      const target = this.opts.apps.find((a) => p.startsWith(`${a.appIdUri}/`) || p.startsWith(`${a.clientId}/`));
      if (!target) throw new Error(`AADSTS500011: The resource principal named ${p} was not found in the tenant.`);
      if (app && app !== target) throw new Error("AADSTS28000: Scopes for multiple resources requested");
      app = target;
      const name = p.split("/").pop()!;
      if (name === ".default") scp.push(...target.exposedScopes);
      else if (!target.exposedScopes.includes(name)) throw new Error(`AADSTS65005: Invalid scope ${name}`);
      else scp.push(name);
    }
    return { app, scp, graph };
  }

  async mintAccessToken(user: MockUser, audience: string, scp: string[], azp: string, ttlSec?: number) {
    return new SignJWT({
      aud: audience,
      tid: user.tid,
      oid: user.oid,
      sub: createHash("sha256").update(user.oid + audience).digest("hex").slice(0, 43),
      preferred_username: user.upn,
      name: user.name,
      scp: scp.join(" "),
      azp,
      azpacr: "1",
      ver: "2.0",
      uti: randomUUID(),
    })
      .setProtectedHeader({ alg: "RS256", kid: this.kid, typ: "JWT" })
      .setIssuer(this.issuer(user.tid))
      .setIssuedAt()
      .setNotBefore("0s")
      .setExpirationTime(`${ttlSec ?? this.opts.accessTokenTtlSec ?? 3600}s`)
      .sign(this.privateKey);
  }

  /** Mint an app-only token (no scp) to test rejection. */
  async mintAppOnlyToken(audience: string, tid = TENANT_ID) {
    return new SignJWT({ aud: audience, tid, oid: randomUUID(), roles: ["Mail.Read"], idtyp: "app", ver: "2.0" })
      .setProtectedHeader({ alg: "RS256", kid: this.kid })
      .setIssuer(this.issuer(tid))
      .setIssuedAt()
      .setExpirationTime("1h")
      .sign(this.privateKey);
  }

  async verify(token: string) {
    const jwks = createLocalJWKSet({ keys: [this.publicJwk] });
    return (await jwtVerify(token, jwks)).payload;
  }

  /** Simulate an admin "Revoke sessions" / password reset for a user. */
  revoke(oid: string) {
    this.revokedAt.set(oid, Math.floor(Date.now() / 1000));
    for (const [k, v] of this.refreshTokens) if (v.user.oid === oid) this.refreshTokens.delete(k);
    this.events.push({ type: "revoke", detail: { oid } });
  }

  isRevoked(oid: unknown, iat: unknown): boolean {
    const t = this.revokedAt.get(String(oid));
    return t !== undefined && Number(iat ?? 0) < t;
  }

  router(): Router {
    const r = express.Router();
    r.use(express.urlencoded({ extended: false }));

    r.get(["/:tenant/v2.0/.well-known/openid-configuration", "/.well-known/openid-configuration/:tenant/v2.0"], (req, res) => {
      const t = req.params.tenant;
      const b = this.opts.baseUrl;
      res.json({
        issuer: this.issuer(t),
        authorization_endpoint: `${b}/${t}/oauth2/v2.0/authorize`,
        token_endpoint: `${b}/${t}/oauth2/v2.0/token`,
        jwks_uri: `${b}/${t}/discovery/v2.0/keys`,
        response_types_supported: ["code"],
        grant_types_supported: ["authorization_code", "refresh_token", "urn:ietf:params:oauth:grant-type:jwt-bearer"],
        code_challenge_methods_supported: ["S256"],
        token_endpoint_auth_methods_supported: ["client_secret_post", "client_secret_basic"],
        scopes_supported: ["openid", "profile", "email", "offline_access"],
        subject_types_supported: ["pairwise"],
        id_token_signing_alg_values_supported: ["RS256"],
      });
    });

    r.get("/:tenant/discovery/v2.0/keys", (_req, res) => {
      res.json({ keys: [this.publicJwk] });
    });

    r.get("/:tenant/oauth2/v2.0/authorize", (req, res) => {
      const q = req.query as Record<string, string>;
      const app = this.findApp(q.client_id);
      if (!app) return void res.status(400).send(`AADSTS700016: Application with identifier '${q.client_id}' was not found`);
      if (!app.redirectUris.includes(q.redirect_uri)) {
        return void res
          .status(400)
          .send(`AADSTS50011: The redirect URI '${q.redirect_uri}' does not match the redirect URIs configured for the application.`);
      }
      if (q.resource) {
        // Entra v2 rejects RFC 8707 resource indicators that don't match the requested scopes.
        return void res.status(400).send("AADSTS9010010: The resource parameter provided in the request doesn't match with the requested scopes.");
      }
      if (q.response_type !== "code") return void res.status(400).send("unsupported response_type");
      try {
        this.resolveResource(q.scope ?? "");
      } catch (e) {
        return void res.status(400).send((e as Error).message);
      }
      const user = this.findUser(q.mock_user ?? q.login_hint);
      if (user) return void this.issueCode(res, user, q);
      // Interactive user picker.
      const hidden = Object.entries(q)
        .map(([k, v]) => `<input type="hidden" name="${esc(k)}" value="${esc(String(v))}">`)
        .join("");
      const buttons = USERS.map(
        (u) => `<button name="mock_user" value="${u.upn}">${esc(u.name)} &lt;${u.upn}&gt;${u.noConsent ? " (no consent)" : ""}</button>`,
      ).join("<br>");
      res.type("html").send(
        `<!doctype html><title>Mock Entra sign-in</title><body style="font-family:sans-serif;max-width:480px;margin:40px auto">
<h2>Mock Microsoft Entra ID</h2><p>Sign in to <b>${esc(app.clientId)}</b> as:</p>
<form method="get" action="">${hidden}${buttons}</form><p style="color:#888">Test environment only.</p></body>`,
      );
    });

    r.post("/:tenant/oauth2/v2.0/token", async (req, res) => {
      const b = req.body as Record<string, string>;
      // client_secret_basic support
      const basic = /^Basic (.+)$/.exec(req.headers.authorization ?? "");
      if (basic) {
        const [id, secret] = Buffer.from(basic[1], "base64").toString().split(":").map(decodeURIComponent);
        b.client_id ??= id;
        b.client_secret ??= secret;
      }
      const fail = (status: number, error: string, desc: string) => {
        this.events.push({ type: "token_error", detail: { grant: b.grant_type, error, desc } });
        res.status(status).json({ error, error_description: desc, error_codes: [Number(/AADSTS(\d+)/.exec(desc)?.[1] ?? 0)] });
      };
      const app = this.findApp(b.client_id);
      if (!app) return fail(400, "unauthorized_client", `AADSTS700016: Application '${b.client_id}' not found`);
      if (b.client_secret !== app.clientSecret) {
        return fail(401, "invalid_client", "AADSTS7000215: Invalid client secret provided.");
      }
      if (b.resource) {
        return fail(400, "invalid_target", "AADSTS9010010: The resource parameter provided in the request doesn't match with the requested scopes.");
      }

      try {
        if (b.grant_type === "authorization_code") {
          const grant = this.codes.get(b.code);
          this.codes.delete(b.code);
          if (!grant || grant.expires < Date.now()) return fail(400, "invalid_grant", "AADSTS70008: The provided authorization code has expired.");
          if (grant.clientId !== app.clientId) return fail(400, "invalid_grant", "AADSTS70000: code was issued to another client");
          if (grant.redirectUri !== b.redirect_uri) return fail(400, "invalid_grant", "AADSTS70000: redirect_uri mismatch");
          if (grant.challenge) {
            const v = createHash("sha256").update(b.code_verifier ?? "").digest("base64url");
            if (v !== grant.challenge) return fail(400, "invalid_grant", "AADSTS501481: The Code_Verifier does not match the code_challenge.");
          }
          return void res.json(await this.issueTokens(grant.user, app, grant.scope));
        }
        if (b.grant_type === "refresh_token") {
          const rt = this.refreshTokens.get(b.refresh_token);
          if (!rt || rt.clientId !== app.clientId) return fail(400, "invalid_grant", "AADSTS70043: The refresh token has expired or is invalid.");
          return void res.json(await this.issueTokens(rt.user, app, b.scope || rt.scope));
        }
        if (b.grant_type === "urn:ietf:params:oauth:grant-type:jwt-bearer") {
          if (b.requested_token_use !== "on_behalf_of") return fail(400, "invalid_request", "requested_token_use must be on_behalf_of");
          let payload;
          try {
            payload = await this.verify(b.assertion);
          } catch (e) {
            return fail(400, "invalid_grant", `AADSTS50013: Assertion failed signature validation. ${(e as Error).message}`);
          }
          if (payload.aud !== app.clientId && payload.aud !== app.appIdUri) {
            return fail(400, "invalid_grant", "AADSTS50013: Assertion audience does not match the Client app presenting the assertion.");
          }
          const user = USERS.find((u) => u.oid === payload.oid);
          if (!user) return fail(400, "invalid_grant", "AADSTS50034: user not found");
          if (this.isRevoked(user.oid, payload.iat)) {
            return fail(400, "invalid_grant", "AADSTS50173: The provided grant has expired due to it being revoked, a fresh auth token is needed.");
          }
          if (user.tid !== req.params.tenant) {
            return fail(400, "invalid_request", "AADSTS50020: OBO must be performed against the user's home tenant");
          }
          if (user.noConsent) {
            return fail(
              400,
              "invalid_grant",
              "AADSTS65001: The user or administrator has not consented to use the application with ID 'mock'. Send an interactive authorization request for this user and resource.",
            );
          }
          const { graph } = this.resolveResource(b.scope ?? "");
          if (!graph) return fail(400, "invalid_scope", "AADSTS70011: OBO scope must target Microsoft Graph in this mock");
          this.events.push({ type: "obo", detail: { oid: user.oid, client: app.clientId } });
          const at = await this.mintAccessToken(user, "https://graph.microsoft.com", ["Mail.ReadWrite", "Calendars.ReadWrite", "Files.ReadWrite.All", "Chat.ReadWrite"], app.clientId);
          return void res.json({ token_type: "Bearer", scope: b.scope, expires_in: 3600, ext_expires_in: 3600, access_token: at });
        }
        return fail(400, "unsupported_grant_type", `AADSTS70003: unsupported grant ${b.grant_type}`);
      } catch (e) {
        return fail(400, "invalid_scope", (e as Error).message);
      }
    });

    r.get("/_entra/events", (_req, res) => res.json(this.events));
    return r;
  }

  private issueCode(res: express.Response, user: MockUser, q: Record<string, string>) {
    const code = randomBytes(24).toString("base64url");
    this.codes.set(code, {
      user,
      clientId: q.client_id,
      redirectUri: q.redirect_uri,
      scope: q.scope ?? "",
      challenge: q.code_challenge,
      method: q.code_challenge_method,
      expires: Date.now() + 5 * 60_000,
    });
    this.events.push({ type: "authorize", detail: { user: user.upn, client: q.client_id } });
    const u = new URL(q.redirect_uri);
    u.searchParams.set("code", code);
    if (q.state) u.searchParams.set("state", q.state);
    res.redirect(302, u.toString());
  }

  private async issueTokens(user: MockUser, client: MockApp, scope: string) {
    const { app, scp } = this.resolveResource(scope);
    const target = app ?? client;
    const audience = target.clientId; // v2 tokens use the app's client id as aud
    const at = await this.mintAccessToken(user, audience, scp.length ? scp : ["User.Read"], client.clientId);
    const out: Record<string, unknown> = {
      token_type: "Bearer",
      scope: scope.split(/\s+/).filter((s) => s !== "offline_access").join(" "),
      expires_in: this.opts.accessTokenTtlSec ?? 3600,
      ext_expires_in: this.opts.accessTokenTtlSec ?? 3600,
      access_token: at,
    };
    if (scope.includes("offline_access")) {
      const rt = randomBytes(32).toString("base64url");
      this.refreshTokens.set(rt, { user, clientId: client.clientId, scope });
      out.refresh_token = rt;
    }
    return out;
  }
}

const esc = (s: string) => s.replace(/[&<>"']/g, (c) => `&#${c.charCodeAt(0)};`);
