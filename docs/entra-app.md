# Entra ID app registration (manual steps)

`deploy/entra/create-entra-app.sh` automates all of this. Use these steps to do it in the portal or to review what the script does.

One app registration plays all three roles:

- the OAuth client Bifrost uses to sign users in
- the API (audience) Hermes validates
- the confidential client that performs On-Behalf-Of to Microsoft Graph

## 1. Register the app

**Entra admin center → App registrations → New registration**

- **Name:** Hermes 365
- **Supported account types:** *Accounts in this organizational directory only* (single tenant). This is recommended and is the setup the e2e suite exercises.
- **Redirect URI:** platform **Web**, value `https://<bifrost-host>/api/oauth/callback`. It must exactly match Bifrost's `mcp_external_client_url` plus `/api/oauth/callback`.

## 2. Expose an API

1. **Expose an API → Application ID URI → Add**, and accept `api://<client-id>`.
2. **Add a scope:**
   - Scope name: `access_as_user`
   - Who can consent: *Admins and users*
   - Fill in the display names and descriptions.
3. **Manifest:** set `"requestedAccessTokenVersion": 2` (on the `api` object, `accessTokenAcceptedVersion` in the legacy manifest).

## 3. API permissions (delegated, Microsoft Graph)

| Purpose | Read/write set | Read-only set |
| --- | --- | --- |
| Sign-in | `openid`, `profile`, `offline_access`, `User.Read` | same |
| Directory / people | `User.Read.All`, `People.Read`, `MailboxSettings.Read` | same |
| Mail | `Mail.ReadWrite`, `Mail.Send` | `Mail.Read` |
| Calendar | `Calendars.ReadWrite`, `Calendars.Read.Shared` | `Calendars.Read`, `Calendars.Read.Shared` |
| Files / SharePoint | `Files.ReadWrite.All`, `Sites.Read.All` | `Files.Read.All`, `Sites.Read.All` |
| Teams | `Chat.ReadWrite`, `ChannelMessage.Read.All`, `ChannelMessage.Send`, `Team.ReadBasic.All`, `Channel.ReadBasic.All` | `Chat.Read`, `ChannelMessage.Read.All`, `Team.ReadBasic.All`, `Channel.ReadBasic.All` |

Also add **My APIs → Hermes 365 → `access_as_user`**. This lets admin consent cover the app's own scope, so users get no consent prompt even when user consent is disabled in your tenant.

Then click **Grant admin consent for <tenant>**.

## 4. Credentials

**Certificates & secrets**: either upload a certificate (recommended) or create a client secret. Bifrost and Hermes use the same credential:

- Bifrost uses it at the token endpoint.
- Hermes uses it for On-Behalf-Of.

If you prefer to keep them separate, register a second "Bifrost client" app, list it under **Expose an API → Authorized client applications**, and give Bifrost that app's ID and secret. Hermes keeps its own.

## 5. Enterprise application settings

**Enterprise applications → Hermes 365 → Properties**:

- **Assignment required = Yes**, then assign the users and groups who may use Hermes.
- Optionally assign the `Hermes.User` app role (an App role you define in the manifest) and set `ENTRA_REQUIRED_ROLES=Hermes.User` on Hermes.

Conditional Access policies targeting *Hermes 365* apply to the interactive sign-in through Bifrost.

## Multi-tenant

Choose *Accounts in any organizational directory*, set `ENTRA_TENANT_ID=organizations` and set `ENTRA_ALLOWED_TENANTS` to the customer tenant GUIDs. Each customer tenant must admin-consent the app.

In Bifrost, use `https://login.microsoftonline.com/organizations/oauth2/v2.0/{authorize,token}`.

This mode is not covered by the Bifrost e2e suite. Bifrost's issuer-binding check may need the tenant-specific URLs, so test it before you roll it out.
