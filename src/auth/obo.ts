import { createHash, randomUUID } from "node:crypto";
import { importPKCS8, SignJWT } from "jose";
import type { Logger } from "pino";
import type { Config } from "../config.js";
import type { UserContext } from "./token.js";

/** Raised when Entra refuses the On-Behalf-Of exchange. */
export class OboError extends Error {
  constructor(
    message: string,
    public readonly entraError: string,
    /** true when the user must sign in / consent again (maps to HTTP 401 for the gateway). */
    public readonly requiresReauth: boolean,
    public readonly status: number,
  ) {
    super(message);
  }
}

interface CachedToken {
  accessToken: string;
  expiresAt: number;
}

const REAUTH_ERRORS = new Set(["invalid_grant", "interaction_required", "consent_required", "login_required"]);
const SKEW_MS = 5 * 60 * 1000;
const MAX_CACHE = 10_000;

/**
 * Exchanges the caller's Entra token (audience = Hermes) for a Microsoft Graph token
 * via the OAuth 2.0 On-Behalf-Of flow. Results are cached per inbound token.
 */
export class OboClient {
  private readonly cache = new Map<string, CachedToken>();
  private readonly inflight = new Map<string, Promise<string>>();
  private signingKey?: CryptoKey;

  constructor(
    private readonly cfg: Config,
    private readonly log: Logger,
    private readonly fetchImpl: typeof fetch = fetch,
  ) {}

  private cacheKey(user: UserContext): string {
    return createHash("sha256").update(user.assertion).digest("base64url");
  }

  /** Drop the cached Graph token for this caller (e.g. after Graph rejected it). */
  invalidate(user: UserContext): void {
    this.cache.delete(this.cacheKey(user));
  }

  async getGraphToken(user: UserContext): Promise<string> {
    const key = this.cacheKey(user);
    const hit = this.cache.get(key);
    if (hit && hit.expiresAt - SKEW_MS > Date.now()) return hit.accessToken;

    const pending = this.inflight.get(key);
    if (pending) return pending;

    const p = this.exchange(user)
      .then((tok) => {
        this.cache.delete(key);
        if (this.cache.size >= MAX_CACHE) this.evict();
        this.cache.set(key, tok);
        return tok.accessToken;
      })
      .finally(() => this.inflight.delete(key));
    this.inflight.set(key, p);
    return p;
  }

  private evict(): void {
    const now = Date.now();
    for (const [k, v] of this.cache) if (v.expiresAt - SKEW_MS <= now) this.cache.delete(k);
    // Still full: drop oldest insertions (Map preserves insertion order).
    const excess = this.cache.size - MAX_CACHE + 1;
    if (excess > 0) {
      let i = 0;
      for (const k of this.cache.keys()) {
        if (i++ >= excess) break;
        this.cache.delete(k);
      }
    }
  }

  tokenEndpoint(tenantId: string): string {
    return `${this.cfg.entra.authorityHost}/${tenantId}/oauth2/v2.0/token`;
  }

  private async exchange(user: UserContext): Promise<CachedToken> {
    // Always exchange against the user's home tenant (required for multi-tenant apps).
    const endpoint = this.tokenEndpoint(user.tenantId);
    const body = new URLSearchParams({
      grant_type: "urn:ietf:params:oauth:grant-type:jwt-bearer",
      client_id: this.cfg.entra.clientId,
      assertion: user.assertion,
      scope: this.cfg.graph.scope,
      requested_token_use: "on_behalf_of",
    });
    if (this.cfg.entra.clientCert) {
      body.set("client_assertion_type", "urn:ietf:params:oauth:client-assertion-type:jwt-bearer");
      body.set("client_assertion", await this.clientAssertion(endpoint));
    } else {
      body.set("client_secret", this.cfg.entra.clientSecret!);
    }

    let res: Response;
    try {
      res = await this.fetchImpl(endpoint, {
        method: "POST",
        headers: { "content-type": "application/x-www-form-urlencoded", accept: "application/json" },
        body,
        signal: AbortSignal.timeout(15_000),
      });
    } catch (err) {
      throw new OboError(`Token endpoint unreachable: ${(err as Error).message}`, "temporarily_unavailable", false, 503);
    }
    const json = (await res.json().catch(() => ({}))) as Record<string, unknown>;
    if (!res.ok || typeof json.access_token !== "string") {
      const error = String(json.error ?? "unknown_error");
      const desc = String(json.error_description ?? res.statusText).split("\r\n")[0];
      this.log.warn({ error, status: res.status, tid: user.tenantId, oid: user.objectId }, "OBO exchange failed");
      // AADSTS65001: the app lacks (admin) consent for the Graph permissions. Signing in
      // again will not fix that, so do not ask the gateway to re-authenticate the user.
      if (/AADSTS65001|AADSTS650052|AADSTS50105/.test(desc)) {
        throw new OboError(
          `Microsoft 365 access is not consented for this app in tenant ${user.tenantId} ` +
            `(an administrator must grant consent or assign the user): ${desc}`,
          error,
          false,
          403,
        );
      }
      const status = res.status >= 500 ? 503 : 401;
      throw new OboError(`On-Behalf-Of exchange failed: ${error}: ${desc}`, error, REAUTH_ERRORS.has(error), status);
    }
    const expiresIn = Number(json.expires_in ?? 3600);
    this.log.debug({ tid: user.tenantId, oid: user.objectId, expiresIn }, "OBO exchange succeeded");
    return { accessToken: json.access_token, expiresAt: Date.now() + expiresIn * 1000 };
  }

  private async clientAssertion(audience: string): Promise<string> {
    const cert = this.cfg.entra.clientCert!;
    this.signingKey ??= await importPKCS8(cert.privateKeyPem, "RS256");
    const x5t = Buffer.from(cert.thumbprint, "hex").toString("base64url");
    return new SignJWT({})
      .setProtectedHeader({ alg: "RS256", typ: "JWT", x5t })
      .setIssuer(this.cfg.entra.clientId)
      .setSubject(this.cfg.entra.clientId)
      .setAudience(audience)
      .setJti(randomUUID())
      .setIssuedAt()
      .setNotBefore("0s")
      .setExpirationTime("10m")
      .sign(this.signingKey);
  }
}
