import { createRemoteJWKSet, jwtVerify, decodeJwt, type JWTPayload } from "jose";
import type { Config } from "../config.js";

export interface UserContext {
  /** Raw bearer token (the OBO assertion). */
  assertion: string;
  tenantId: string;
  objectId: string;
  upn?: string;
  name?: string;
  scopes: string[];
  roles: string[];
  expiresAt: number;
}

export class AuthError extends Error {
  constructor(
    message: string,
    /** RFC 6750 error code. */
    public readonly code: "invalid_request" | "invalid_token" | "insufficient_scope",
    public readonly status: 401 | 403 = code === "insufficient_scope" ? 403 : 401,
  ) {
    super(message);
  }
}

/**
 * Validates Entra ID access tokens issued for the Hermes API (audience = Hermes app)
 * and turns them into a {@link UserContext}.
 */
export class TokenValidator {
  private readonly jwks: ReturnType<typeof createRemoteJWKSet>;

  constructor(private readonly cfg: Config) {
    this.jwks = createRemoteJWKSet(new URL(cfg.entra.jwksUri), {
      cooldownDuration: 30_000,
      cacheMaxAge: 6 * 60 * 60 * 1000,
    });
  }

  async validate(token: string): Promise<UserContext> {
    let unverified: JWTPayload;
    try {
      unverified = decodeJwt(token);
    } catch {
      throw new AuthError("Malformed access token", "invalid_token");
    }
    const tid = String(unverified.tid ?? "").toLowerCase();
    if (!tid) throw new AuthError("Token has no tenant (tid) claim", "invalid_token");
    if (!this.tenantAllowed(tid)) {
      throw new AuthError(`Tenant ${tid} is not allowed to use this server`, "invalid_token");
    }

    const issuers = [`${this.cfg.entra.authorityHost}/${tid}/v2.0`];
    if (this.cfg.entra.acceptV1Tokens) issuers.push(`https://sts.windows.net/${tid}/`);

    let payload: JWTPayload;
    try {
      ({ payload } = await jwtVerify(token, this.jwks, {
        issuer: issuers,
        audience: this.cfg.entra.audiences,
        algorithms: ["RS256"],
        clockTolerance: 60,
      }));
    } catch (err) {
      throw new AuthError(`Access token validation failed: ${(err as Error).message}`, "invalid_token");
    }

    // Only delegated (user) tokens can be exchanged On-Behalf-Of a user.
    const scp = typeof payload.scp === "string" ? payload.scp.split(" ").filter(Boolean) : [];
    const roles = Array.isArray(payload.roles) ? payload.roles.map(String) : [];
    if (payload.idtyp === "app" || scp.length === 0) {
      throw new AuthError("App-only tokens are not accepted; a delegated user token is required", "invalid_token");
    }
    if (!scp.includes(this.cfg.entra.requiredScope)) {
      throw new AuthError(`Token is missing required scope "${this.cfg.entra.requiredScope}"`, "insufficient_scope");
    }
    const required = this.cfg.entra.requiredRoles;
    if (required.length > 0 && !required.some((r) => roles.includes(r))) {
      throw new AuthError(`User is not assigned a required app role (${required.join(", ")})`, "insufficient_scope");
    }
    const oid = typeof payload.oid === "string" ? payload.oid : undefined;
    if (!oid) throw new AuthError("Token has no oid claim", "invalid_token");

    return {
      assertion: token,
      tenantId: tid,
      objectId: oid,
      upn: (payload.preferred_username ?? payload.upn ?? payload.unique_name) as string | undefined,
      name: payload.name as string | undefined,
      scopes: scp,
      roles,
      expiresAt: (payload.exp ?? 0) * 1000,
    };
  }

  private tenantAllowed(tid: string): boolean {
    const allowed = this.cfg.entra.allowedTenants;
    return allowed.includes("*") || allowed.includes(tid);
  }
}
