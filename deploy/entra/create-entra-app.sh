#!/usr/bin/env bash
# Create the Microsoft Entra ID app registration ("enterprise app") for Hermes 365.
#
# One app is used for everything:
#   * Bifrost signs each user in to it (authorization code + PKCE, per-user OAuth)
#   * Hermes validates the resulting access token (audience = this app)
#   * Hermes exchanges that token On-Behalf-Of the user for Microsoft Graph
#
# Requirements: Azure CLI (`az login` as an admin who can create apps and grant
# admin consent - e.g. Cloud Application Administrator + Privileged Role Admin
# for consent), and jq. Azure Cloud Shell has both.
#
# Usage:
#   ./create-entra-app.sh --bifrost-url https://bifrost.contoso.com [options]
#
# Options:
#   --name NAME              Display name (default "Hermes 365")
#   --bifrost-url URL        Public base URL of Bifrost (redirect = URL/api/oauth/callback). Repeatable.
#   --readonly               Request read-only Graph permissions (pair with HERMES_TOOL_MODE=readonly)
#   --multi-tenant           Allow users from other Entra tenants (AzureADMultipleOrgs)
#   --assignment-required    Only users/groups assigned to the enterprise app may sign in (recommended)
#   --no-admin-consent       Do not grant tenant-wide admin consent (users would be prompted instead)
#   --secret-years N         Client secret lifetime in years (default 1)
set -euo pipefail

NAME="Hermes 365"
REDIRECTS=()
READONLY=0
AUDIENCE="AzureADMyOrg"
ASSIGNMENT=0
CONSENT=1
YEARS=1

while [[ $# -gt 0 ]]; do
  case "$1" in
    --name) NAME="$2"; shift 2 ;;
    --bifrost-url) REDIRECTS+=("${2%/}/api/oauth/callback"); shift 2 ;;
    --readonly) READONLY=1; shift ;;
    --multi-tenant) AUDIENCE="AzureADMultipleOrgs"; shift ;;
    --assignment-required) ASSIGNMENT=1; shift ;;
    --no-admin-consent) CONSENT=0; shift ;;
    --secret-years) YEARS="$2"; shift 2 ;;
    -h|--help) sed -n '2,27p' "$0"; exit 0 ;;
    *) echo "Unknown option: $1" >&2; exit 2 ;;
  esac
done
[[ ${#REDIRECTS[@]} -gt 0 ]] || { echo "--bifrost-url is required" >&2; exit 2; }
command -v az >/dev/null || { echo "Azure CLI (az) is required" >&2; exit 1; }
command -v jq >/dev/null || { echo "jq is required" >&2; exit 1; }

GRAPH_APP_ID="00000003-0000-0000-c000-000000000000"

# Delegated Microsoft Graph permissions used by the Hermes tools.
if [[ $READONLY == 1 ]]; then
  SCOPES=(openid profile offline_access User.Read User.Read.All People.Read MailboxSettings.Read
          Mail.Read Calendars.Read Calendars.Read.Shared Files.Read.All Sites.Read.All
          Chat.Read ChannelMessage.Read.All Team.ReadBasic.All Channel.ReadBasic.All)
else
  SCOPES=(openid profile offline_access User.Read User.Read.All People.Read MailboxSettings.Read
          Mail.ReadWrite Mail.Send Calendars.ReadWrite Calendars.Read.Shared Files.ReadWrite.All Sites.Read.All
          Chat.ReadWrite ChannelMessage.Read.All ChannelMessage.Send Team.ReadBasic.All Channel.ReadBasic.All)
fi

TENANT_ID=$(az account show --query tenantId -o tsv)
echo "==> Tenant: $TENANT_ID"

echo "==> Resolving Microsoft Graph permission ids"
GRAPH_SCOPES_JSON=$(az ad sp show --id "$GRAPH_APP_ID" --query "oauth2PermissionScopes[].{value:value,id:id}" -o json)
RESOURCE_ACCESS=$(jq -c --argjson all "$GRAPH_SCOPES_JSON" -n '$ARGS.positional
  | map(. as $v | ($all[] | select(.value == $v) | {id: .id, type: "Scope"}) // error("Unknown Graph scope: \($v)"))' \
  --args "${SCOPES[@]}")

echo "==> Creating app registration \"$NAME\""
APP_ID=$(az ad app create \
  --display-name "$NAME" \
  --sign-in-audience "$AUDIENCE" \
  --web-redirect-uris "${REDIRECTS[@]}" \
  --query appId -o tsv)
OBJECT_ID=$(az ad app show --id "$APP_ID" --query id -o tsv)
echo "    appId (client id): $APP_ID"

SCOPE_ID=$(cat /proc/sys/kernel/random/uuid 2>/dev/null || uuidgen)
ROLE_ID=$(cat /proc/sys/kernel/random/uuid 2>/dev/null || uuidgen)

BODY=$(jq -n \
  --arg appId "$APP_ID" --arg scopeId "$SCOPE_ID" --arg roleId "$ROLE_ID" '{
  identifierUris: ["api://\($appId)"],
  api: {
    requestedAccessTokenVersion: 2,
    oauth2PermissionScopes: [{
      id: $scopeId,
      value: "access_as_user",
      type: "User",
      isEnabled: true,
      adminConsentDisplayName: "Access Microsoft 365 through Hermes",
      adminConsentDescription: "Allows AI agents connected through the gateway to access Microsoft 365 (mail, calendar, files, Teams) as the signed-in user.",
      userConsentDisplayName: "Access your Microsoft 365 data through Hermes",
      userConsentDescription: "Allows your AI agents to read and act on your mail, calendar, files and Teams on your behalf."
    }]
  },
  appRoles: [{
    id: $roleId,
    value: "Hermes.User",
    displayName: "Hermes user",
    description: "Can use Hermes 365 from AI agents",
    allowedMemberTypes: ["User"],
    isEnabled: true
  }],
  web: { implicitGrantSettings: { enableIdTokenIssuance: false, enableAccessTokenIssuance: false } }
}')

echo "==> Exposing api://$APP_ID/access_as_user (v2 tokens) and Graph permissions"
az rest --method PATCH --uri "https://graph.microsoft.com/v1.0/applications/$OBJECT_ID" \
  --headers "Content-Type=application/json" --body "$BODY" >/dev/null

# Second pass (the scope must exist first): request Graph delegated permissions AND this
# app's own access_as_user scope, so tenant-wide admin consent covers both and users are
# never shown a consent prompt (required when user consent is disabled in the tenant).
az rest --method PATCH --uri "https://graph.microsoft.com/v1.0/applications/$OBJECT_ID" \
  --headers "Content-Type=application/json" \
  --body "$(jq -n --arg appId "$APP_ID" --arg scopeId "$SCOPE_ID" --arg graph "$GRAPH_APP_ID" --argjson access "$RESOURCE_ACCESS" '{
    requiredResourceAccess: [
      { resourceAppId: $graph, resourceAccess: $access },
      { resourceAppId: $appId, resourceAccess: [{ id: $scopeId, type: "Scope" }] }
    ]}')" >/dev/null

echo "==> Creating enterprise application (service principal)"
SP_ID=$(az ad sp create --id "$APP_ID" --query id -o tsv 2>/dev/null || az ad sp show --id "$APP_ID" --query id -o tsv)
az rest --method PATCH --uri "https://graph.microsoft.com/v1.0/servicePrincipals/$SP_ID" \
  --headers "Content-Type=application/json" \
  --body "$(jq -n --argjson req "$([[ $ASSIGNMENT == 1 ]] && echo true || echo false)" \
    '{appRoleAssignmentRequired: $req, tags: ["WindowsAzureActiveDirectoryIntegratedApp", "HideApp"]}')" >/dev/null
[[ $ASSIGNMENT == 1 ]] && echo "    Assignment required: assign users/groups under Enterprise applications > $NAME > Users and groups"

echo "==> Creating client secret ($YEARS year(s))"
SECRET=$(az ad app credential reset --id "$APP_ID" --display-name "hermes-$(date +%Y%m%d)" --years "$YEARS" --append --query password -o tsv)

if [[ $CONSENT == 1 ]]; then
  echo "==> Granting tenant-wide admin consent (retrying while the directory replicates)"
  for i in 1 2 3 4 5 6; do
    if az ad app permission admin-consent --id "$APP_ID" >/dev/null 2>&1; then echo "    granted"; break; fi
    [[ $i == 6 ]] && echo "    WARNING: admin consent failed; grant it in the portal (API permissions > Grant admin consent)"
    sleep 10
  done
fi

if [[ $AUDIENCE == "AzureADMyOrg" ]]; then HERMES_TENANT="$TENANT_ID"; ALLOWED="$TENANT_ID"; else HERMES_TENANT="organizations"; ALLOWED="$TENANT_ID"; fi
AUTH_TENANT=$([[ $AUDIENCE == "AzureADMyOrg" ]] && echo "$TENANT_ID" || echo "organizations")

cat <<OUT

================================================================================
Done. Store the secret in your secret manager - it is shown only once.

--- Hermes 365 environment -----------------------------------------------------
ENTRA_TENANT_ID=$HERMES_TENANT
ENTRA_CLIENT_ID=$APP_ID
ENTRA_CLIENT_SECRET=$SECRET
ENTRA_ALLOWED_TENANTS=$ALLOWED
HERMES_TOOL_MODE=$([[ $READONLY == 1 ]] && echo readonly || echo readwrite)
PUBLIC_BASE_URL=https://<hermes-host>

--- Bifrost: MCP Gateway > New MCP Server --------------------------------------
Connection type : HTTP
Connection URL  : https://<hermes-host>/mcp
Auth type       : Per-User OAuth 2.0
Client ID       : $APP_ID
Client Secret   : (the secret above)
Authorize URL   : https://login.microsoftonline.com/$AUTH_TENANT/oauth2/v2.0/authorize
Token URL       : https://login.microsoftonline.com/$AUTH_TENANT/oauth2/v2.0/token
Scopes          : api://$APP_ID/access_as_user, offline_access
Redirect URI(s) registered: ${REDIRECTS[*]}
================================================================================
OUT
