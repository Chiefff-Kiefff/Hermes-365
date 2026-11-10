# Troubleshooting

`GET https://<hermes-host>/` shows the effective configuration: resource URL, OAuth URLs, scopes and enabled tools. Hermes logs are JSON. Search for `rejected access token`, `OBO exchange failed` and `tool call failed`.

| Symptom | Cause / fix |
| --- | --- |
| Entra error `AADSTS9010010` (resource parameter doesn't match scopes) | Bifrost discovered the endpoints and sent an RFC 8707 `resource`. Enter the Authorize and Token URLs explicitly in Bifrost. |
| `AADSTS50011` redirect URI mismatch | The app's Web redirect URI must equal Bifrost's `mcp_external_client_url` + `/api/oauth/callback`. |
| `AADSTS65001` / Hermes returns 403 "not consented" | Grant admin consent, including the app's own `access_as_user` scope. Re-run consent after adding permissions. |
| `AADSTS50105` / 403 | Assignment is required and the user isn't assigned to the enterprise app. |
| Hermes 401 `Tenant … is not allowed` | Add the tenant to `ENTRA_ALLOWED_TENANTS` (multi-tenant). |
| Hermes 401 `unexpected "aud" claim` | The token was requested for another resource. Use the scope `api://<client-id>/access_as_user`, or add the App ID URI to `ENTRA_AUDIENCES`. |
| Hermes 403 `missing required scope` | Bifrost's scopes must include `api://<client-id>/access_as_user`. |
| Users are prompted to sign in every hour | `offline_access` is missing from the Bifrost scopes, so no refresh token is issued. |
| Bifrost: OAuth request to Hermes blocked | Hermes is on a private address. Add its host to Bifrost's OAuth private network allowlist. |
| Bifrost: issuer mismatch | `ENTRA_TENANT_ID` must be the tenant GUID, not a domain, so the advertised issuer matches Entra's metadata exactly. |
| Tool error `Microsoft Graph error 403` | The user lacks access to that resource, or the permission isn't consented (for example `ChannelMessage.Read.All` needs admin consent). |
| `files_read` says "Binary file type" | The format has no text extraction. Office formats are converted to PDF by Graph first; images are not supported. |
