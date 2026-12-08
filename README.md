# User 365 MCP

A Microsoft 365 MCP server that gives AI agents access to each user's **own** Outlook mail, calendar, OneDrive/SharePoint files, Teams chats and channels, and people directory, like the Claude, ChatGPT and Copilot Microsoft 365 connectors do. It runs behind an MCP gateway such as **Bifrost**, which handles **per-user OAuth**.

- **Per-user, least-privilege access.** Every call runs as the signed-in user through the Entra ID On-Behalf-Of (OBO) flow. Hermes never uses app-only permissions, so users only see data they can already see in Microsoft 365. Conditional Access, MFA and assignment rules still apply.
- **Stateless.** Hermes stores no tokens. Bifrost holds each user's refresh token, and Hermes keeps short-lived Graph tokens in memory only. You can scale it horizontally behind a load balancer.
- **Standards-based.** It uses the MCP Streamable HTTP transport, RFC 9728 protected-resource metadata, RFC 6750 `WWW-Authenticate` challenges and OAuth 2.0 with PKCE.
- **Tested end to end** against a real Bifrost gateway (v2.5.1) with a mock Entra ID and Microsoft Graph. See [Test environment](#test-environment).

```
 Agent (Claude Code, Cursor, custom...)
   │  MCP  + identity (virtual key / SSO / x-bf-mcp-session-id)
   ▼
 Bifrost MCP gateway ──── per_user_oauth ────►  Microsoft Entra ID
   │  Authorization: Bearer <user token, aud = Hermes app>     (authorize / token / refresh)
   ▼
 Hermes 365  ── validate JWT (issuer, audience, tenant, scope) ──► On-Behalf-Of ──► Entra ID
   │  Graph token for *that* user (cached in memory until expiry)
   ▼
 Microsoft Graph  (mail · calendar · OneDrive/SharePoint · Teams · people)
```

## Tools

40 tools. The ✏️ tools change data, and `HERMES_TOOL_MODE=readonly` hides them. Every tool carries MCP `readOnlyHint` / `destructiveHint` annotations.

| Area | Tools |
| --- | --- |
| People | `get_me`, `search_people`, `get_user` (with manager / direct reports) |
| Mail | `outlook_email_search` (KQL or filters, paging), `outlook_get_message`, `outlook_get_thread`, `outlook_list_folders`, `outlook_get_attachment` (text from PDF/Word/CSV…), ✏️ `outlook_create_draft`, ✏️ `outlook_send_mail`, ✏️ `outlook_reply`, ✏️ `outlook_forward`, ✏️ `outlook_update_message`, ✏️ `outlook_move_message` |
| Calendar | `outlook_calendar_search`, `outlook_get_event`, `outlook_list_calendars`, `find_meeting_availability` (free/busy), `find_meeting_times`, ✏️ `outlook_create_event` (with optional Teams link), ✏️ `outlook_update_event`, ✏️ `outlook_respond_to_event`, ✏️ `outlook_delete_event` |
| Files | `files_search` (OneDrive + SharePoint), `files_list`, `files_recent`, `files_shared_with_me`, `files_read` (Word, PDF, text; PowerPoint/Excel through Graph's PDF conversion), `sharepoint_search_sites`, `sharepoint_list_drives`, ✏️ `files_upload_text`, ✏️ `files_create_folder` |
| Teams | `teams_list_teams`, `teams_list_channels`, `teams_list_channel_messages`, `teams_list_chats`, `teams_list_chat_messages`, `teams_search_messages`, ✏️ `teams_send_chat_message`, ✏️ `teams_send_channel_message` |

## Going live

### 1. Create the Entra ID enterprise app

Run this in Azure Cloud Shell, or anywhere that has `az` and `jq`, as an admin:

```bash
./deploy/entra/create-entra-app.sh --bifrost-url https://bifrost.contoso.com --assignment-required
```

The script:

- registers a single-tenant app with redirect URI `https://bifrost.contoso.com/api/oauth/callback`
- exposes the `api://<client-id>/access_as_user` scope and selects v2 access tokens
- adds a `Hermes.User` app role
- requests the delegated Graph permissions the tools need (`--readonly` requests the read-only set)
- creates the enterprise application, with **assignment required** so only the users or groups you assign can sign in
- creates a client secret
- grants tenant-wide admin consent, covering Graph *and* the app's own scope, so users never see a consent prompt

It prints the exact Hermes environment variables and Bifrost settings to use. To do this by hand instead, follow [docs/entra-app.md](docs/entra-app.md).

Then assign users or groups under **Entra admin center → Enterprise applications → Hermes 365 → Users and groups**.

### 2. Deploy Hermes

```bash
cp .env.example .env    # fill in the values printed by the script
docker build -t hermes-365 .
docker run -d --init --env-file .env -p 8080:8080 hermes-365
```

Put Hermes behind TLS (a reverse proxy, ingress, Azure Container Apps or App Service) and set `TRUST_PROXY=1`. Bifrost must be able to reach `https://<hermes-host>/mcp`. Hermes needs outbound HTTPS to `login.microsoftonline.com` and `graph.microsoft.com`. Health check: `GET /healthz`. `GET /` returns a configuration summary, including the exact OAuth URLs and scopes Bifrost needs.

To use a certificate instead of a client secret (recommended), upload the certificate to the app registration and set `ENTRA_CLIENT_CERT_PATH` (PKCS#8 PEM private key) and `ENTRA_CLIENT_CERT_THUMBPRINT`.

### 3. Add Hermes to Bifrost

In **MCP Gateway → New MCP Server**:

| Field | Value |
| --- | --- |
| Name | `hermes365` (Bifrost names cannot contain hyphens) |
| Connection | HTTP, `https://<hermes-host>/mcp` |
| Auth type | **Per-User OAuth 2.0** |
| Client ID / Secret | from step 1 |
| Authorize URL | `https://login.microsoftonline.com/<tenant-id>/oauth2/v2.0/authorize` |
| Token URL | `https://login.microsoftonline.com/<tenant-id>/oauth2/v2.0/token` |
| Scopes | `api://<client-id>/access_as_user`, `offline_access` |

> **Important:** enter the Authorize and Token URLs explicitly. If they are left blank, Bifrost discovers them and adds an RFC 8707 `resource` parameter, which Entra v2 rejects (AADSTS9010010).

Also set:

- `mcp_external_client_url` to Bifrost's public URL. It must match the redirect URI registered in step 1.
- If Hermes sits on a private network, add its host to **MCP Settings → OAuth Private Network Allowlist**.

The config.json equivalent is in [deploy/bifrost/hermes365.mcp-client.json](deploy/bifrost/hermes365.mcp-client.json).

Click **Create**, then sign in once as an admin. Bifrost uses that sign-in to discover the tool list.

### 4. Users connect their agents

Agents connect to Bifrost's `/mcp` endpoint using a virtual key, SSO, or `x-bf-mcp-session-id`. On a user's first Hermes tool call, Bifrost returns a sign-in link. The user signs in with their Microsoft account, and from then on every call runs as that user. Bifrost refreshes tokens automatically. If the user's Entra session is revoked, or a password reset or Conditional Access change requires a new sign-in, Hermes returns `401 invalid_token` and Bifrost asks the user to sign in again (this path is covered by the e2e suite). Users can review and revoke their connections on Bifrost's **MCP Sessions** page.

## Configuration

| Variable | Default | Description |
| --- | --- | --- |
| `PUBLIC_BASE_URL` | **required** | External base URL of Hermes. The MCP resource is `PUBLIC_BASE_URL + MCP_PATH`. |
| `PORT` / `HOST` / `MCP_PATH` | `8080` / `0.0.0.0` / `/mcp` | Listener settings |
| `ENTRA_TENANT_ID` | **required** | Tenant GUID, or `organizations` for a multi-tenant app |
| `ENTRA_CLIENT_ID` | **required** | App (client) ID |
| `ENTRA_CLIENT_SECRET` | | Client secret, or use a certificate: |
| `ENTRA_CLIENT_CERT_PATH` / `_PRIVATE_KEY` + `ENTRA_CLIENT_CERT_THUMBPRINT` | | PKCS#8 PEM key and SHA-1 thumbprint |
| `ENTRA_ALLOWED_TENANTS` | your tenant | Comma-separated tenant GUIDs allowed to call Hermes. Required for multi-tenant; `*` allows any tenant. |
| `ENTRA_AUDIENCES` | `<client-id>,api://<client-id>` | Accepted token audiences |
| `ENTRA_REQUIRED_SCOPE` | `access_as_user` | Delegated scope the token must carry |
| `ENTRA_REQUIRED_ROLES` | | Optionally require an app role (for example `Hermes.User`) |
| `ENTRA_ACCEPT_V1_TOKENS` | `true` | Also accept `sts.windows.net` (v1) issuers |
| `HERMES_TOOL_MODE` | `readwrite` | `readonly` hides every tool that changes data |
| `HERMES_DISABLED_TOOLS` | | Comma-separated tool names to hide |
| `HERMES_MAX_CONTENT_CHARS` / `HERMES_MAX_DOWNLOAD_BYTES` | `100000` / `25 MiB` | Output and download limits |
| `TRUST_PROXY`, `LOG_LEVEL`, `GRAPH_TIMEOUT_MS` | | Operational settings |

## Security model

- **Token validation:** RS256 signature checked against Entra JWKS, plus issuer (per tenant), audience, expiry, tenant allow-list and the required scope (and role, if configured). App-only tokens are rejected, so only delegated user tokens are accepted.
- **Missing permissions:** if the app lacks admin consent or the user is not assigned (AADSTS65001/50105), Hermes returns `403` with an explanation instead of `401`, so the gateway does not loop the user through sign-in.
- **Graph access** uses only the user's delegated permissions. Write tools are flagged with MCP annotations so agents can ask for confirmation, and you can hide them all with read-only mode.
- **Audit logging:** each tool call is logged as structured JSON with tenant, user object ID, UPN, tool, outcome and latency. Message content is never logged, and bearer tokens are redacted.

## Test environment

The test environment is one command. It needs Docker and nothing from Microsoft:

```bash
./testenv/run.sh          # builds, starts mock Entra+Graph, Hermes and real Bifrost, runs the e2e suite
./testenv/run.sh --down   # same, then tears everything down
```

It starts:

- `mock-m365`: a mock Entra ID (OIDC discovery, JWKS, authorization code + PKCE, refresh, On-Behalf-Of, session revocation) plus a mock Microsoft Graph with per-user mailboxes, calendars, drives and Teams data
- `hermes`: this server
- `bifrost`: the official `maximhq/bifrost` image configured with Hermes as a `per_user_oauth` server

The e2e suite ([testenv/e2e/bifrost-e2e.ts](testenv/e2e/bifrost-e2e.ts)) checks:

- RFC 9728 discovery
- Bifrost admin verification and tool discovery
- the gateway tool list
- per-user sign-in links and completing them
- identity isolation between users
- read and write tools through the gateway
- OBO per user
- Bifrost session rows
- tenant rejection
- revocation, then re-prompt, then resumed access

The stack stays up after the run so you can explore it:

- Bifrost UI on `:8080` (admin / `hermes-testenv-admin`)
- Hermes on `:8081`
- mock state on `:9000/_mock/state`

Add `127.0.0.1 mock-m365 hermes bifrost` to `/etc/hosts` to click through the sign-in pages in a browser.

The unit and integration tests run in about 5 seconds with no Docker:

```bash
npm ci && npm test
```

## Development

```bash
npm run dev        # tsx watch
npm run typecheck
npm test           # vitest: auth, OAuth flow, every tool, read-only mode, revocation, extraction
npm run mock       # run the mock Entra+Graph locally on :9000
```

More detail: [docs/architecture.md](docs/architecture.md) · [docs/entra-app.md](docs/entra-app.md) · [docs/troubleshooting.md](docs/troubleshooting.md)
