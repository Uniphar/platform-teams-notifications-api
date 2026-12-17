# Environment Setup Guide

This guide describes the manual steps to provision the infrastructure for the Platform Teams Notifications API. In normal circumstances the infra team handles this. This document is intended for situations where that is not the case, or for contributors who need to understand how the environment is structured.

> For local development setup (dev tunnels, debug bot, appsettings, etc.) see the [README](../README.md#local-setup).

---

## Prerequisites

- [Azure CLI](https://learn.microsoft.com/en-us/cli/azure/install-azure-cli) installed and authenticated (`az login`)
- Contributor access on the target resource group
- Privileged Role Administrator or Global Administrator in Entra ID (for granting Graph API admin consent), able to consent to the `AppRoleAssignment.ReadWrite.All` and `Application.Read.All` Graph scopes used in step 2
- An existing AKS cluster with a workload identity service principal already configured

---

## 1. Bot Service

The API communicates with Teams via an Azure Bot Service. The bot's identity is the **workload identity service principal** that the AKS pod already uses — no separate app registration is needed for non-debug environments.

### 1a. Deploy the Bot Service

The `devops/bot.bicep` template provisions the bot service, the Teams channel, and diagnostic settings in a single deployment. Alert rules are managed separately as Dash0 resources in `devops/dash0/` and deployed by the CD pipeline.

```bash
ENVIRONMENT=dev          # dev | test | prod
RESOURCE_GROUP=<resource-group-name>
SUBSCRIPTION_ID=<subscription-id>
LOG_ANALYTICS_ID=<log-analytics-workspace-resource-id>

# Retrieve the App ID of the workload identity service principal
BOT_APP_ID=$(az ad sp list \
  --display-name "<workload-identity-service-principal-name>" \
  --query "[0].appId" -o tsv)

az account set --subscription "$SUBSCRIPTION_ID"

az deployment group create \
  --resource-group "$RESOURCE_GROUP" \
  --name "deploy-$(date +%Y%m%d%H%M%S)-teams-bot" \
  --template-file devops/bot.bicep \
  --parameters \
    botName="platform-teams-notification-api-${ENVIRONMENT}-bot" \
    teamsBotAppId="$BOT_APP_ID" \
    environment="$ENVIRONMENT" \
    endpoint="https://platform.${ENVIRONMENT}.uniphar.ie/platform-teams-notification-api/api/messages" \
    logAnalyticsWorkspaceId="$LOG_ANALYTICS_ID"
```

---

## 2. Microsoft Graph API Permissions

The workload identity service principal needs the following **application** (daemon/non-interactive) permissions on Microsoft Graph. These require admin consent and cannot be delegated.

| Permission                                                | Purpose                                                           |
| --------------------------------------------------------- | ----------------------------------------------------------------- |
| `Group.ReadWrite.All`                                     | Create groups, update membership, manage private/shared channels  |
| `Team.Create`                                             | Create new Microsoft Teams                                        |
| `TeamSettings.ReadWrite.All`                              | Read and update team settings                                     |
| `TeamMember.ReadWrite.All`                                | Manage team membership (supplements `Group.ReadWrite.All`)        |
| `ChannelMember.ReadWrite.All`                             | Add/remove users from channels, including private/shared channels |
| `ChannelSettings.ReadWrite.All`                           | Read and update channel settings                                  |
| `ChannelMessage.Read.All`                                 | Read all channel messages across the tenant                       |
| `ChannelMessage.Send`                                     | Send messages as the bot into any channel                         |
| `Chat.ReadWrite.All`                                      | Read/write all chat messages (1:1 and group) and send messages    |
| `ChatMember.ReadWrite.All`                                | Add/remove members from chats                                     |
| `AppCatalog.ReadWrite.All`                                | Read app IDs from the Teams app catalog                           |
| `TeamsAppInstallation.Read.All`                           | Read all installed Teams apps in the tenant                       |
| `TeamsAppInstallation.ReadWriteAndConsentSelfForUser.All` | Install/uninstall the app for a user                              |
| `TeamsAppInstallation.ReadWriteAndConsentSelfForChat.All` | Install/uninstall the app for a chat                              |
| `TeamsAppInstallation.ReadWriteAndConsentSelfForTeam.All` | Install/uninstall the app for a team                              |
| `Files.ReadWrite.All`                                     | Read/write files in Teams channels (SharePoint-backed)            |
| `User.Read.All`                                           | Resolve user IDs when adding members to teams/chats/channels      |

### Grant the Permissions

The following PowerShell snippet uses the `Az` and `Microsoft.Graph` modules to assign the roles. Review the list first and remove permissions you do not need (least privilege); in particular `Chat.ReadWrite.All` and `ChannelMessage.Read.All` are very broad, and `TeamMember.ReadWrite.All` may be redundant with `Group.ReadWrite.All`. Run it once per environment after the service principal is in place.

```powershell
# Interactive sign-in with the scopes needed to assign app roles
Connect-MgGraph -Scopes "AppRoleAssignment.ReadWrite.All", "Application.Read.All" -NoWelcome

$servicePrincipalName = "<workload-identity-service-principal-name>"

$permissions = @(
    "Group.ReadWrite.All"
    "Team.Create"
    "TeamSettings.ReadWrite.All"
    "TeamMember.ReadWrite.All"
    "ChannelMember.ReadWrite.All"
    "ChannelSettings.ReadWrite.All"
    "ChannelMessage.Read.All"
    "ChannelMessage.Send"
    "Chat.ReadWrite.All"
    "ChatMember.ReadWrite.All"
    "AppCatalog.ReadWrite.All"
    "TeamsAppInstallation.Read.All"
    "TeamsAppInstallation.ReadWriteAndConsentSelfForUser.All"
    "TeamsAppInstallation.ReadWriteAndConsentSelfForChat.All"
    "TeamsAppInstallation.ReadWriteAndConsentSelfForTeam.All"
    "Files.ReadWrite.All"
    "User.Read.All"
)

$sp = Get-AzADServicePrincipal -DisplayName $servicePrincipalName

if (-not $sp) { throw "Service principal '$servicePrincipalName' not found." }

$graphSp = Get-AzADServicePrincipal -Filter "displayName eq 'Microsoft Graph'"
$roles   = $graphSp.AppRole | Where-Object { $permissions -contains $_.Value }

foreach ($role in $roles) {
    $exists = Get-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $sp.Id |
              Where-Object { $_.AppRoleId -eq $role.Id -and $_.ResourceId -eq $graphSp.Id }
    if (-not $exists) {
        Write-Host "Granting: $($role.Value)"
        New-MgServicePrincipalAppRoleAssignment `
            -ServicePrincipalId $sp.Id `
            -PrincipalId $sp.Id `
            -ResourceId $graphSp.Id `
            -AppRoleId $role.Id
    }
}
```

---

## 3. Debug Bot (Local Development Only)

For local development a separate app registration is used because the workload identity uses federation and cannot provide a client secret. See the [Local Setup section in the README](../README.md#local-setup) for the full walkthrough.

The steps at a high level are:

1. Create a dedicated app registration for the debug bot:

   ```bash
   az ad app create \
     --display-name "platform-teams-notification-api-debug-bot" \
     --sign-in-audience AzureADMyOrg
   ```

2. Create a service principal for it:

   ```bash
   DEBUG_BOT_APP_ID=$(az ad app list \
     --display-name "platform-teams-notification-api-debug-bot" \
     --query "[0].appId" -o tsv)

   az ad sp create --id "$DEBUG_BOT_APP_ID"
   ```

3. Deploy the bot service pointing at your dev tunnel endpoint (see the README for tunnel setup):

   ```bash
   RESOURCE_GROUP=<resource-group-name>
   LOG_ANALYTICS_ID=<log-analytics-workspace-resource-id>

   az deployment group create \
     --resource-group "$RESOURCE_GROUP" \
     --name "deploy-$(date +%Y%m%d%H%M%S)-teams-debug-bot" \
     --template-file devops/bot.bicep \
     --parameters \
       botName="platform-teams-notification-api-debug-bot" \
       teamsBotAppId="$DEBUG_BOT_APP_ID" \
       environment="debug" \
       endpoint="https://<your-tunnel>.devtunnels.ms/platform-teams-notification-api/api/messages" \
       logAnalyticsWorkspaceId="$LOG_ANALYTICS_ID"
   ```

4. Grant the debug bot only the Graph permissions it needs for local testing (run the PowerShell snippet from [step 2](#2-microsoft-graph-api-permissions) with a reduced `$permissions` list, substituting `platform-teams-notification-api-debug-bot` as the service principal name).

5. Create a client secret for local use and add it to `appsettings.local.json` (see the [README](../README.md#local-setup)).

---

## 4. Teams App Manifest

Once the bot service is running you need to register the Teams application. See the [Initial create of the app section in the README](../README.md#initial-create-of-the-app) for full instructions.

In brief:

1. Go to [https://dev.teams.microsoft.com/apps](https://dev.teams.microsoft.com/apps) and create a new app from the manifest template in `src/Teams.Notifications.Api/appManifest/<ENV>` (`dev`, `test`, `prod`, or `debug_bot`).
2. Replace the `manifest.id`, `bots.botId`, and `webApplicationInfo.id` with the App ID of the bot service you deployed in step 1 (this is the **Microsoft App ID** shown under **Bot Services → Configuration**).
3. Submit the app for approval.
4. Approve the pending app at [https://admin.teams.microsoft.com/policies/manage-apps](https://admin.teams.microsoft.com/policies/manage-apps) (requires Teams admin or PIM elevation). Filter by **Custom app** or search by name. Propagation can take a few hours; using Teams in the browser tends to be faster.
