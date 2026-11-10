# Architecture

## Request flow

1. An agent calls a Hermes tool through Bifrost's `/mcp` endpoint with an identity: a virtual key, an SSO user, or `x-bf-mcp-session-id`.
2. Bifrost looks up its stored Entra token for that `(identity, hermes365)` pair.
   - If there is none, it returns a sign-in link: Bifrost consent page → Entra authorize (PKCE) → `/api/oauth/callback`.
   - Bifrost refreshes the token with the refresh token (`offline_access`) before it expires.
3. Bifrost POSTs the JSON-RPC request to Hermes with `Authorization: Bearer <token>`. That token's audience is the Hermes app and it carries scope `access_as_user`.
4. Hermes (`src/auth/token.ts`) validates the token:
   - JWKS signature (RS256)
   - issuer `https://login.microsoftonline.com/<tid>/v2.0`, or v1 `sts.windows.net`
   - audience
   - tenant allow-list
   - delegated scope (`scp`), with app-only tokens rejected
   - optional app role
5. For `tools/call`, Hermes (`src/auth/obo.ts`) exchanges the token On-Behalf-Of the user for a Graph token. It does this before running the tool, so a token or consent problem comes back as HTTP 401/403, which the gateway understands, rather than as a tool error. The Graph token is cached in memory, keyed by a hash of the inbound token, until 5 minutes before it expires.
6. The tool calls Microsoft Graph (`src/graph/client.ts`):
   - It retries 429/5xx with `Retry-After`.
   - On a 401 (for example a revoked session under continuous access evaluation), it drops the cached token and re-exchanges once. If Entra refuses, the next request gets `401 invalid_token` and Bifrost asks the user to sign in again.
   - It only follows `@odata.nextLink` URLs on the Graph host.

## Transport

Hermes uses MCP Streamable HTTP in **stateless** mode: a new MCP server instance per POST, JSON responses, and no session IDs. `GET` and `DELETE` on `/mcp` return 405. This matches Bifrost's per-call connections for per-user clients and allows horizontal scaling with no sticky sessions.

## Discovery

- `GET /.well-known/oauth-protected-resource[/mcp]` returns the RFC 9728 document: `resource`, `authorization_servers` = the Entra v2 issuer, and `scopes_supported`.
- 401 responses carry `WWW-Authenticate: Bearer resource_metadata="…", scope="…"`.
- Bifrost uses this to check that the MCP server still points at the authorization server its credentials came from.

## Source layout

| Path | Purpose |
| --- | --- |
| `src/config.ts` | Environment parsing and validation |
| `src/auth/token.ts` | Entra access token validation |
| `src/auth/obo.ts` | On-Behalf-Of exchange (secret or certificate) with cache and in-flight de-duplication |
| `src/graph/client.ts` | Microsoft Graph REST client |
| `src/tools/*.ts` | Tool definitions (zod schemas + handlers) |
| `src/mcp.ts` | Per-request MCP server, tool registration, annotations, audit log |
| `src/server.ts` | Express app: metadata, health, auth middleware, MCP endpoint |
| `testenv/mock/` | Mock Entra ID + Graph for tests and the docker test environment |
| `testenv/e2e/` | End-to-end suite against real Bifrost |
