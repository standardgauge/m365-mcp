// main.bicep — Full-stack deployment for M365 MCP server.
// Creates: Storage Account + settings snapshot account (settings-backup.bicep)
// + Key Vault + Container Registry + Log Analytics (with the audit table and its
// data collection rule) + Application Insights + Container App + Custom Domain
// binding.
//
// No storage key exists anywhere in the deployment: the account has shared-key
// access disabled and the app reaches it with its runtime identity. The client
// secret and both credential-at-rest keys live in Key Vault (key-vault.bicep);
// the Container App holds references to them, not values.
//
// Usage:
//   az deployment group create \
//     --resource-group rg-m365-mcp \
//     --template-file infra/main.bicep \
//     --parameters infra/parameters.dev.json

import { sameKey } from 'key-checks.bicep'
import { indexUrlProblem } from 'index-address.bicep'

@description('Azure region for all resources.')
param location string = resourceGroup().location

@description('Short name prefix used for all resource names.')
param appName string = 'm365-mcp'

@description('Container image tag to deploy.')
param imageTag string = 'latest'

@description('Custom domain for the Container App (e.g. your-mcp-host.example.com). Leave empty to skip.')
param customDomain string = ''

@description('Key Vault name, globally unique. The default is derived from the resource group.')
param keyVaultName string = 'kv-${uniqueString(resourceGroup().id)}'

// ── Settings backup (infra/settings-backup.bicep, docs/settings-backup.md) ─────
@description('Storage account for settings snapshots, globally unique. Separate from the settings tables.')
param settingsBackupAccountName string = replace('st${appName}bak', '-', '')

@description('Days each settings snapshot is kept and cannot be changed or deleted.')
param settingsBackupRetentionDays int = 90

@description('Retention policy state on the snapshot account. Deploy Unlocked, lock it at go-live (docs/customer-go-live.md), then pass Locked from then on.')
@allowed([
  'Unlocked'
  'Locked'
])
param settingsBackupRetentionState string = 'Unlocked'

@description('Action group for the "settings change without a snapshot" alert. Optional.')
param settingsBackupAlertActionGroupId string = ''
@description('Replicas kept running at all times. 1 is the default; 2 keeps a second replica up so one crash does not cut every user off while a replacement starts, at the cost of a second always-on replica (docs/operations-runbook.md, Scaling).')
@minValue(1)
@maxValue(3)
param minReplicas int = 1

@description('Create the Container Apps environment zone-redundant, inside a virtual network this template creates, so replicas are spread across the region\'s availability zones. Off by default. Azure fixes this when the environment is created: an existing install moves to a new environment instead (docs/zone-redundancy.md). When on, at least two replicas run whatever minReplicas says.')
param zoneRedundant bool = false

@description('Container Apps environment name. Change it only to create a second environment beside an existing one, as the move in docs/zone-redundancy.md does.')
param environmentName string = '${appName}-env'

@description('Container App name, also the image repository and the container name. Change it only together with environmentName, for the move in docs/zone-redundancy.md: an app cannot change environments.')
param containerAppName string = appName

@description('Address space of the virtual network created when zoneRedundant is true. The environment takes the first /23; the rest stays free for other subnets, such as a private database subnet (docs/zone-redundancy.md, Network layout).')
param vnetAddressPrefix string = '10.40.0.0/16'

@description('Infrastructure subnet for the environment, inside vnetAddressPrefix. A Consumption-only environment needs a /23 or larger.')
param infrastructureSubnetPrefix string = '10.40.0.0/23'

@description('Add four subnets for a companion service run beside this server in the same virtual network: one for its own Container Apps environment, one delegated to Azure Database for PostgreSQL flexible server, one for private endpoints and one for a backup-age check\'s environment, with security rules on the first and the fourth. Off by default. Needs zoneRedundant, because the virtual network exists only then. The companion service\'s own templates take the subnet ids the <appName>-companion-subnets deployment outputs (docs/zone-redundancy.md, Subnets for a companion service).')
param companionSubnets bool = false

@description('The companion service\'s Container Apps environment subnet, inside vnetAddressPrefix. Used only when companionSubnets is true. Delegated to Microsoft.App/environments for a workload profiles environment, which needs a /27 or larger.')
param companionEnvironmentSubnetPrefix string = '10.40.4.0/23'

@description('The companion service\'s database subnet, delegated to PostgreSQL flexible server, inside vnetAddressPrefix. Used only when companionSubnets is true.')
param companionDatabaseSubnetPrefix string = '10.40.2.0/24'

@description('The companion service\'s private endpoint subnet, inside vnetAddressPrefix. Used only when companionSubnets is true.')
param companionPrivateEndpointSubnetPrefix string = '10.40.3.0/24'

@description('The companion service\'s backup-age check environment subnet, inside vnetAddressPrefix. Used only when companionSubnets is true. Delegated to Microsoft.App/environments for a workload profiles environment, which needs a /27 or larger.')
param companionBackupCheckSubnetPrefix string = '10.40.6.0/27'

@description('Add one undelegated subnet for a short-lived evaluation machine: a virtual machine that stands in for an index during an evaluation and is deleted at the end. Its security group lets in companionEvaluationPort from this server\'s subnet only, and lets out HTTP and HTTPS to the internet and Azure DNS, nothing in the network. Off by default; not for a lasting index. Needs zoneRedundant, because the virtual network exists only then. The machine\'s template takes the subnet id the <appName>-evaluation-subnet deployment outputs (docs/zone-redundancy.md, A subnet for an evaluation machine).')
param companionEvaluationSubnet bool = false

@description('The evaluation machine\'s subnet, inside vnetAddressPrefix. Used only when companionEvaluationSubnet is true.')
param companionEvaluationSubnetPrefix string = '10.40.6.32/27'

@description('The one port the evaluation machine is reached on from this server\'s subnet: the port its index writer listens on. Used only when companionEvaluationSubnet is true.')
@minValue(1)
@maxValue(65535)
param companionEvaluationPort int = 443

@description('Also deploy the sync-only copy: the same image as a second Container App with MCP_RUN_MODE=sync, no address, only the index grant settings, and managed identities of its own, which this app never gets (docs/sync-copy.md). Off by default; with it off nothing here changes.')
param syncCopy bool = false

// ── Secrets (passed in at deploy time — never hard-code) ──────────────────────
@secure()
param azureClientId string
@secure()
param azureClientSecret string
@secure()
param azureTenantId string

// — credential-at-rest hardening keys.
// Generate fresh values per environment with `openssl rand -hex 32` and pass
// them in at deploy time. NEVER reuse across tenants or environments. They,
// and azureClientSecret, are written to Key Vault, not to the Container App.
@secure()
@description('64-hex-char HMAC-SHA256 key for hashing session tokens at rest.')
param mcpSessionHmacKey string
@secure()
@description('64-hex-char AES-256-GCM data encryption key for access tokens and MSAL cache at rest.')
param mcpDataEncryptionKey string

@secure()
@description('64-hex-char key for index grants and the change feed\'s cursors (MCP_INDEX_GRANT_KEY). Needed only with syncCopy, which writes it to Key Vault for the sync copy alone. Must not be either key above.')
param mcpIndexGrantKey string = ''

// The separate grant registration a grant's refresh token is redeemed with,
// and the mail window (docs/index-grants.md, Settings). Needed only with
// syncCopy, which refuses the deployment without them.
@description('Client id of the separate grant registration (MCP_INDEX_GRANT_CLIENT_ID). Needed only with syncCopy. Must not be azureClientId.')
param mcpIndexGrantClientId string = ''
@secure()
@description('Client secret of the grant registration (MCP_INDEX_GRANT_CLIENT_SECRET). Needed only with syncCopy, which writes it to Key Vault for the sync copy alone.')
param mcpIndexGrantClientSecret string = ''
@description('How many days of mail a grant may read, 1 to 3650 (MCP_INDEX_MAIL_WINDOW_DAYS). Needed only with syncCopy; there is no default.')
param mcpIndexMailWindowDays int = 0
@description('Sync operations one grant may run in a UTC day (MCP_INDEX_GRANT_DAILY_OPERATIONS). 0 leaves the code\'s default of 10,000.')
param mcpIndexGrantDailyOperations int = 0

// The index (docs/search-by-meaning.md, docs/index-sync.md). Each pair is set
// on its app only when it is given, so an install that leaves them empty
// deploys exactly what it did before. A URL the image would refuse or ignore is
// refused here, wherever a template can tell (infra/index-address.bicep).
@description('HTTPS base address of the index the answering app calls for search by meaning and the index console (SEARCH_BY_MEANING_INDEX_URL), at a private address. Empty sets nothing. Give it with searchByMeaningIndexAudience. The app calls the index with its system-assigned identity.')
param searchByMeaningIndexUrl string = ''
@description('The index\'s Entra audience (SEARCH_BY_MEANING_INDEX_AUDIENCE). Needed with searchByMeaningIndexUrl.')
param searchByMeaningIndexAudience string = ''
@description('The index writer\'s base URL, which the sync copy\'s loop calls (MCP_INDEX_WRITER_URL): https, at a private address. Used only with syncCopy; empty sets nothing. Give it with mcpIndexWriterAudience. The loop calls the writer as the sync copy\'s own identity, <appName>-sync.')
param mcpIndexWriterUrl string = ''
@description('The Entra audience the index writer checks tokens against (MCP_INDEX_WRITER_AUDIENCE). Needed with mcpIndexWriterUrl.')
param mcpIndexWriterAudience string = ''

// ── Derived names ──────────────────────────────────────────────────────────────
var acrName = replace('${appName}acr', '-', '')
var storageAccountName = replace('st${appName}', '-', '')    // e.g. stm365mcp

var auditDcrName = '${appName}-audit-dcr'

// A zone-redundant environment spreads replicas across zones only when there
// are at least two of them, so the option raises a lower minReplicas to 2.
var effectiveMinReplicas = zoneRedundant ? max(minReplicas, 2) : minReplicas

var vnetName = '${appName}-vnet'
var infrastructureSubnetName = 'container-apps'

// The companion subnets live in the virtual network, which exists only with
// zoneRedundant. Asking for them without it fails the deployment rather than
// quietly building nothing.
var companionSubnetsActive = companionSubnets ? (zoneRedundant ? true : fail('companionSubnets needs zoneRedundant=true: the subnets go in the virtual network that option creates')) : false
var companionEnvironmentSubnetName = 'companion-apps'
var companionDatabaseSubnetName = 'companion-database'
var companionPrivateEndpointSubnetName = 'companion-private-endpoints'
var companionBackupCheckSubnetName = 'companion-backup-check'
var companionNsgName = '${appName}-companion-nsg'
var companionBackupCheckNsgName = '${appName}-companion-backup-check-nsg'
// The evaluation subnet lives in the virtual network too, and stands apart from
// companionSubnets: neither needs the other.
var companionEvaluationSubnetActive = companionEvaluationSubnet ? (zoneRedundant ? true : fail('companionEvaluationSubnet needs zoneRedundant=true: the subnet goes in the virtual network that option creates')) : false
var companionEvaluationSubnetName = 'companion-evaluation'
var companionEvaluationNsgName = '${appName}-companion-evaluation-nsg'

// Startup, readiness and liveness probes against GET /health on the container
// port. Kept in probes.json rather than inline because the deploy workflow
// converges the same definition onto apps that were never deployed from Bicep;
// src/__tests__/containerPortInvariant.test.ts holds its port to the image's.
var probes = loadJsonContent('probes.json')

// The answering app's index settings, only when given. Both or neither: the
// image takes a URL without an audience, or one that isn't https, as no index
// at all, and answers by keyword without saying why (src/services/meaningBackend.ts).
var searchByMeaningIndexEnv = (empty(trim(searchByMeaningIndexUrl)) && empty(trim(searchByMeaningIndexAudience))) ? [] : [
  { name: 'SEARCH_BY_MEANING_INDEX_URL',      value: empty(indexUrlProblem(searchByMeaningIndexUrl)) ? trim(searchByMeaningIndexUrl) : fail('searchByMeaningIndexUrl ${indexUrlProblem(searchByMeaningIndexUrl)}') }
  { name: 'SEARCH_BY_MEANING_INDEX_AUDIENCE', value: empty(trim(searchByMeaningIndexAudience)) ? fail('searchByMeaningIndexAudience is needed with searchByMeaningIndexUrl') : trim(searchByMeaningIndexAudience) }
]

// Server-side default deny entries (src/services/denyList.ts), enforced on top
// of the admin-managed tables: unreachable before an admin seeds them, and
// clearing a table can't un-deny them. This template denies sensitive Outlook
// mail folders, matched case-insensitively by folder display name.
// The answering app and the sync copy both take this one value. The change
// feed reads through grants in the sync copy and applies the sync copy's own
// defaults, so a default the answering app enforced and the sync copy lacked
// would be readable through a grant, and the two copies' policy revision
// digests would differ (docs/sync-copy.md). syncCopyDefaultsInvariant.test.ts
// holds the two equal in the snapshots.
var defaultDenyEnv = [
  { name: 'DEFAULT_MAIL_DENY_FOLDERS', value: 'Finance,HR,Legal,IR,Management' }
]

// Storage Table Data Contributor: read and write entities and create tables.
// The runtime identity's only role on the storage account.
var storageTableDataContributorRoleId = '0a9a7e1f-b9d0-4cc4-a60d-0319b160aaa3'

// AcrPull built-in role
var acrPullRoleId = '7f951dda-4ed3-4680-a7ca-43fe172d538d'

// Monitoring Metrics Publisher: the only role the Logs Ingestion API needs to
// accept an upload, and it is granted on the audit DCR alone.
var monitoringMetricsPublisherRoleId = '3913510d-42f4-4e42-8a64-420c390055eb'

// ── Storage Account (sessions, MSAL cache, policy and settings, audit copy) ───
// Sessions and the MSAL cache are ephemeral: a user who loses them signs in
// again. Policy and per-person settings are not, and Table Storage has no
// backup or point-in-time restore of its own, so the server copies them to the
// write-once snapshot account in settings-backup.bicep after every change.
resource storageAccount 'Microsoft.Storage/storageAccounts@2023-01-01' = {
  // checkov:skip=CKV_AZURE_43: storage account name is derived from appName param; naming convention is compliant (lowercase alphanumeric, 3-24 chars) but Checkov cannot statically evaluate the var expression
  // checkov:skip=CKV_AZURE_206: ZRS provides zone redundancy within the region. Session and MSAL cache rows are repopulated by signing in again; the policy and settings rows that are not are copied to the separate snapshot account (settings-backup.bicep) after every change, so cross-region replication of this account would add no recovery point.
  // checkov:skip=CKV_AZURE_35: Container App on Consumption workload profile reaches storage over its public endpoint; Azure Container Apps is not on the Storage trusted-services bypass list, so defaultAction:Deny would break runtime table storage access. Every request needs an Entra token with a data role (shared-key access is off). Network restriction requires VNet injection with private endpoint — separate architectural enhancement.
  name: storageAccountName
  location: location
  sku: {
    name: 'Standard_ZRS'  // zone-redundant within region; upgradeable to GRS if data durability SLA requires it
  }
  kind: 'StorageV2'
  properties: {
    supportsHttpsTrafficOnly: true
    minimumTlsVersion: 'TLS1_2'
    allowBlobPublicAccess: false
    // Entra authorization only: no account key, connection string or SAS
    // signed with one is accepted. The app uses runtimeIdentity below.
    allowSharedKeyAccess: false
    defaultToOAuthAuthentication: true
  }
}

// Pre-create the required tables via Table Services
resource tableService 'Microsoft.Storage/storageAccounts/tableServices@2023-01-01' = {
  parent: storageAccount
  name: 'default'
}

resource mcpSessionsTable 'Microsoft.Storage/storageAccounts/tableServices/tables@2023-01-01' = {
  parent: tableService
  name: 'mcpSessions'
}

resource mcpMsalCacheTable 'Microsoft.Storage/storageAccounts/tableServices/tables@2023-01-01' = {
  parent: tableService
  name: 'mcpMsalCache'
}

resource globalDenyListTable 'Microsoft.Storage/storageAccounts/tableServices/tables@2023-01-01' = {
  parent: tableService
  name: 'GlobalDenyList'
}

resource userDenyListTable 'Microsoft.Storage/storageAccounts/tableServices/tables@2023-01-01' = {
  parent: tableService
  name: 'UserDenyList'
}

resource serviceSettingsTable 'Microsoft.Storage/storageAccounts/tableServices/tables@2023-01-01' = {
  parent: tableService
  name: 'serviceSettings'
}

resource allowedSitesTable 'Microsoft.Storage/storageAccounts/tableServices/tables@2023-01-01' = {
  parent: tableService
  name: 'allowedSites'
}

// ── Runtime identity: reads Key Vault and Table Storage ───────────────────────
// User-assigned for the same ordering reason as acrPullIdentity: the Container
// App resolves its Key Vault references while it is being created, so the
// identity and its vault role have to exist first.
resource runtimeIdentity 'Microsoft.ManagedIdentity/userAssignedIdentities@2023-01-31' = {
  name: '${appName}-runtime'
  location: location
}

resource storageDataRoleAssignment 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  scope: storageAccount
  name: guid(storageAccount.id, runtimeIdentity.id, storageTableDataContributorRoleId)
  properties: {
    roleDefinitionId: subscriptionResourceId('Microsoft.Authorization/roleDefinitions', storageTableDataContributorRoleId)
    principalId: runtimeIdentity.properties.principalId
    principalType: 'ServicePrincipal'
  }
}

// ── Key Vault: client secret and credential-at-rest keys ──────────────────────
module keyVault 'key-vault.bicep' = {
  name: '${appName}-key-vault'
  params: {
    location: location
    vaultName: keyVaultName
    readerPrincipalId: runtimeIdentity.properties.principalId
    logAnalyticsWorkspaceId: logAnalyticsWorkspace.id
    azureClientSecret: azureClientSecret
    mcpSessionHmacKey: mcpSessionHmacKey
    mcpDataEncryptionKey: mcpDataEncryptionKey
  }
}

// ── Azure Container Registry ──────────────────────────────────────────────────
resource acr 'Microsoft.ContainerRegistry/registries@2023-07-01' = {
  // checkov:skip=CKV_AZURE_139: ACR public networking disabled after private endpoint is provisioned; Container Apps Consumption requires public routing until custom VNet integration is configured
  // checkov:skip=CKV_AZURE_163: Vulnerability scanning is enabled via Microsoft Defender for Containers at subscription scope, not at the registry resource level
  // checkov:skip=CKV_AZURE_166: ACR quarantine requires a dedicated quarantine processor pipeline to release images before Container Apps can pull them; enabling without this infrastructure blocks all deployments. Image security scanning is handled by Microsoft Defender for Containers at subscription scope.
  name: acrName
  location: location
  sku: {
    name: 'Standard'  // Standard SKU for better retention, content trust, and geo-replication capabilities
  }
  properties: {
    adminUserEnabled: false  // CKV_AZURE_137: use managed identity (AcrPull role) instead of admin credentials
  }
}

// ── User-assigned identity for ACR pull (must exist before Container App is created) ──
// Using user-assigned identity avoids the first-deploy ordering problem: system-assigned
// identity does not exist until after the Container App is provisioned, but image pull
// needs AcrPull permission during provisioning. User-assigned identity is created and
// granted AcrPull first, so image pull succeeds on first deploy.
resource acrPullIdentity 'Microsoft.ManagedIdentity/userAssignedIdentities@2023-01-31' = {
  name: '${appName}-acr-pull'
  location: location
}

// ── Grant user-assigned identity AcrPull on the registry (before Container App) ─
resource acrPullRoleAssignment 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  scope: acr
  name: guid(acr.id, acrPullIdentity.id, acrPullRoleId)
  properties: {
    roleDefinitionId: subscriptionResourceId('Microsoft.Authorization/roleDefinitions', acrPullRoleId)
    principalId: acrPullIdentity.properties.principalId
    principalType: 'ServicePrincipal'
  }
}

// ── Log Analytics Workspace (90-day retention for MCP access logs) ────────────
//: retentionInDays=90 satisfies the 90-day MCP access log target
// in the AI Tool Permissioning framework.
resource logAnalyticsWorkspace 'Microsoft.OperationalInsights/workspaces@2022-10-01' = {
  name: '${appName}-logs'
  location: location
  properties: {
    retentionInDays: 90
    sku: {
      name: 'PerGB2018'
    }
  }
}

// ── Audit trail: custom table + data collection rule (Logs Ingestion API) ─────
// The authoritative audit record. Every logAccess event lands in
// M365McpAudit_CL in this workspace; see infra/audit-ingestion.bicep and
// docs/operations-runbook.md (Audit trail in Log Analytics).
module auditIngestion 'audit-ingestion.bicep' = {
  name: '${appName}-audit-ingestion'
  params: {
    location: location
    workspaceName: logAnalyticsWorkspace.name
    dataCollectionRuleName: auditDcrName
  }
}

// ── Settings snapshots: separate account, Entra only, write-once ──────────────
module settingsBackup 'settings-backup.bicep' = {
  name: '${appName}-settings-backup'
  // The alert queries the audit table, so it is created after it.
  dependsOn: [
    auditIngestion
  ]
  params: {
    location: location
    accountName: settingsBackupAccountName
    runtimePrincipalId: runtimeIdentity.properties.principalId
    retentionDays: settingsBackupRetentionDays
    retentionPolicyState: settingsBackupRetentionState
    logAnalyticsWorkspaceId: logAnalyticsWorkspace.id
    alertActionGroupId: settingsBackupAlertActionGroupId
  }
}

// ── Application Insights (workspace-based, linked to Log Analytics) ────────────
resource applicationInsights 'Microsoft.Insights/components@2020-02-02' = {
  name: '${appName}-insights'
  location: location
  kind: 'web'
  properties: {
    Application_Type: 'web'
    WorkspaceResourceId: logAnalyticsWorkspace.id
  }
}

// ── Companion service subnets (companionSubnets option only) ─────────────────
// The security group and the subnet ids are in companion-subnets.bicep, a
// module deployed only with the option on, so with it off this template's
// resources and outputs are what they were before the option existed. The ids
// are that deployment's outputs: az deployment group show -n
// <appName>-companion-subnets (docs/zone-redundancy.md).
module companionNetwork 'companion-subnets.bicep' = if (companionSubnetsActive) {
  name: '${appName}-companion-subnets'
  params: {
    location: location
    nsgName: companionNsgName
    vnetName: vnetName
    serverSubnetPrefix: infrastructureSubnetPrefix
    environmentSubnetName: companionEnvironmentSubnetName
    environmentSubnetPrefix: companionEnvironmentSubnetPrefix
    databaseSubnetName: companionDatabaseSubnetName
    databaseSubnetPrefix: companionDatabaseSubnetPrefix
    privateEndpointSubnetName: companionPrivateEndpointSubnetName
    privateEndpointSubnetPrefix: companionPrivateEndpointSubnetPrefix
    backupCheckNsgName: companionBackupCheckNsgName
    registryEndpointGroupName: '${appName}-companion-registry-endpoint'
    backupCheckSubnetName: companionBackupCheckSubnetName
    backupCheckSubnetPrefix: companionBackupCheckSubnetPrefix
  }
}

// Empty unless companionSubnets is on, so the network's subnet list is what it
// was before the option existed.
var companionSubnetList = companionSubnetsActive ? [
  {
    // Delegated: the companion runs a workload profiles environment, whose
    // outbound dependencies fit the rules in companion-subnets.bicep.
    name: companionEnvironmentSubnetName
    properties: {
      addressPrefix: companionEnvironmentSubnetPrefix
      networkSecurityGroup: {
        id: resourceId('Microsoft.Network/networkSecurityGroups', companionNsgName)
      }
      delegations: [
        {
          name: 'container-apps-environments'
          properties: {
            serviceName: 'Microsoft.App/environments'
          }
        }
      ]
    }
  }
  {
    name: companionDatabaseSubnetName
    properties: {
      addressPrefix: companionDatabaseSubnetPrefix
      delegations: [
        {
          name: 'postgresql-flexible-server'
          properties: {
            serviceName: 'Microsoft.DBforPostgreSQL/flexibleServers'
          }
        }
      ]
    }
  }
  {
    name: companionPrivateEndpointSubnetName
    properties: {
      addressPrefix: companionPrivateEndpointSubnetPrefix
    }
  }
  {
    // The backup-age check's own environment, also workload profiles, behind
    // a security group of its own (companion-subnets.bicep).
    name: companionBackupCheckSubnetName
    properties: {
      addressPrefix: companionBackupCheckSubnetPrefix
      networkSecurityGroup: {
        id: resourceId('Microsoft.Network/networkSecurityGroups', companionBackupCheckNsgName)
      }
      delegations: [
        {
          name: 'container-apps-environments'
          properties: {
            serviceName: 'Microsoft.App/environments'
          }
        }
      ]
    }
  }
] : []

// ── Evaluation machine subnet (companionEvaluationSubnet option only) ─────────
// The security group and the subnet id are in evaluation-subnet.bicep, a
// module deployed only with the option on, so with it off this template's
// resources and outputs are what they were before the option existed. The id
// is that deployment's output: az deployment group show -n
// <appName>-evaluation-subnet (docs/zone-redundancy.md).
module evaluationNetwork 'evaluation-subnet.bicep' = if (companionEvaluationSubnetActive) {
  name: '${appName}-evaluation-subnet'
  params: {
    location: location
    nsgName: companionEvaluationNsgName
    vnetName: vnetName
    serverSubnetPrefix: infrastructureSubnetPrefix
    subnetName: companionEvaluationSubnetName
    subnetPrefix: companionEvaluationSubnetPrefix
    port: companionEvaluationPort
  }
}

// Empty unless companionEvaluationSubnet is on. Not delegated: a virtual
// machine can't go on a subnet delegated to Microsoft.App/environments.
var companionEvaluationSubnetList = companionEvaluationSubnetActive ? [
  {
    name: companionEvaluationSubnetName
    properties: {
      addressPrefix: companionEvaluationSubnetPrefix
      networkSecurityGroup: {
        id: resourceId('Microsoft.Network/networkSecurityGroups', companionEvaluationNsgName)
      }
    }
  }
] : []

// ── Virtual network (zone-redundant option only) ──────────────────────────────
// Created only when zoneRedundant is true: Azure allows a zone-redundant
// environment only inside a virtual network. The environment takes one /23
// (Consumption-only environments need that much). With companionSubnets the
// network also carries a companion service's four subnets, and with
// companionEvaluationSubnet an evaluation machine's, declared above
// (docs/zone-redundancy.md, Network layout). Declare any subnet here, not
// beside the template: a re-run of this template sends the network's whole
// subnet list and would try to remove one it does not know about.
resource vnet 'Microsoft.Network/virtualNetworks@2024-05-01' = if (zoneRedundant) {
  name: vnetName
  location: location
  properties: {
    addressSpace: {
      addressPrefixes: [
        vnetAddressPrefix
      ]
    }
    subnets: concat([
      {
        // Not delegated: a Consumption-only environment takes an undelegated
        // subnet. Workload profiles environments are the ones that delegate.
        name: infrastructureSubnetName
        properties: {
          addressPrefix: infrastructureSubnetPrefix
        }
      }
    ], companionSubnetList, companionEvaluationSubnetList)
  }
  dependsOn: [
    companionNetwork
    evaluationNetwork
  ]
}

// ── Container Apps Environment (Consumption) ───────────────────────────────────
// With zoneRedundant false the properties are exactly what they were before
// the option existed, so a default deployment is unchanged. Neither setting
// can be changed on an existing environment.
var caeBaseProperties = {
  zoneRedundant: zoneRedundant
      appLogsConfiguration: {
        destination: 'log-analytics'
        logAnalyticsConfiguration: {
          customerId: logAnalyticsWorkspace.properties.customerId
          sharedKey: logAnalyticsWorkspace.listKeys().primarySharedKey
        }
      }
}

var caeNetworkProperties = zoneRedundant ? {
  vnetConfiguration: {
    infrastructureSubnetId: resourceId('Microsoft.Network/virtualNetworks/subnets', vnetName, infrastructureSubnetName)
    // Ingress stays public, as without the option.
    internal: false
  }
} : {}

resource cae 'Microsoft.App/managedEnvironments@2023-05-01' = {
  name: environmentName
  location: location
  dependsOn: [
    vnet
  ]
  properties: union(caeBaseProperties, caeNetworkProperties)
}

// ── Derived URLs (depend on custom domain) ─────────────────────────────────────
var effectiveDomain = !empty(customDomain) ? customDomain : '${containerAppName}.${cae.properties.defaultDomain}'
var oauthRedirectUri = 'https://${effectiveDomain}/api/auth/callback'
var frontendUrl = 'https://${effectiveDomain}/admin'

// ── Container App ──────────────────────────────────────────────────────────────
resource containerApp 'Microsoft.App/containerApps@2023-05-01' = {
  name: containerAppName
  location: location
  dependsOn: [
    acrPullRoleAssignment      // ensure AcrPull RBAC is assigned before Container App pulls from ACR
    storageDataRoleAssignment  // and the runtime identity can reach storage before the first request
  ]
  identity: {
    type: 'SystemAssigned, UserAssigned'
    userAssignedIdentities: {
      '${acrPullIdentity.id}': {}
      '${runtimeIdentity.id}': {}
    }
  }
  properties: {
    managedEnvironmentId: cae.id
    configuration: {
      ingress: {
        external: true
        // Container listens on 8080 so the Functions host can run as a non-root
        // user (privileged port 80 is unbindable non-root — see Dockerfile,
        // F8 /). Public 80→443 redirect is unaffected (ACA edge).
        targetPort: 8080
        transport: 'auto'
        allowInsecure: false
      }
      registries: [
        {
          server: acr.properties.loginServer
          identity: acrPullIdentity.id  // user-assigned identity; AcrPull granted before Container App is created
        }
      ]
      secrets: [
        {
          name: 'azure-client-id'
          value: azureClientId
        }
        // Key Vault references: the Container App stores the URI, the runtime
        // identity resolves the value. Versioned URIs, so a new version in the
        // vault does not rotate a key until a deployment points here.
        {
          name: 'azure-client-secret'
          keyVaultUrl: keyVault.outputs.clientSecretUri
          identity: runtimeIdentity.id
        }
        {
          name: 'azure-tenant-id'
          value: azureTenantId
        }
        {
          name: 'oauth-redirect-uri'
          value: oauthRedirectUri
        }
        {
          name: 'frontend-url'
          value: frontendUrl
        }
        {
          name: 'mcp-session-hmac-key'
          keyVaultUrl: keyVault.outputs.sessionHmacKeyUri
          identity: runtimeIdentity.id
        }
        {
          name: 'mcp-data-encryption-key'
          keyVaultUrl: keyVault.outputs.dataEncryptionKeyUri
          identity: runtimeIdentity.id
        }
        {
          name: 'appinsights-connection-string'
          value: applicationInsights.properties.ConnectionString
        }
      ]
    }
    template: {
      containers: [
        {
          name: containerAppName
          image: '${acr.properties.loginServer}/${containerAppName}:${imageTag}'
          resources: {
            cpu: json('0.5')
            memory: '1Gi'
          }
          probes: probes
          env: concat([
            { name: 'AZURE_CLIENT_ID',                 secretRef: 'azure-client-id' }
            { name: 'AZURE_CLIENT_SECRET',              secretRef: 'azure-client-secret' }
            { name: 'AZURE_TENANT_ID',                  secretRef: 'azure-tenant-id' }
            { name: 'OAUTH_REDIRECT_URI',               secretRef: 'oauth-redirect-uri' }
            { name: 'FRONTEND_URL',                     secretRef: 'frontend-url' }
            { name: 'MCP_SESSION_HMAC_KEY',             secretRef: 'mcp-session-hmac-key' }
            { name: 'MCP_DATA_ENCRYPTION_KEY',          secretRef: 'mcp-data-encryption-key' }
            { name: 'APPLICATIONINSIGHTS_CONNECTION_STRING', secretRef: 'appinsights-connection-string' }
            // Table Storage over Entra auth (src/services/storageClient.ts). Not
            // secrets: the endpoint is public and the client id names an identity
            // only this app can obtain tokens for.
            { name: 'AZURE_STORAGE_TABLE_ENDPOINT',     value: storageAccount.properties.primaryEndpoints.table }
            { name: 'AZURE_STORAGE_IDENTITY_CLIENT_ID', value: runtimeIdentity.properties.clientId }
            // Audit trail → Log Analytics. Not secrets: the endpoint and rule id
            // only work for a caller holding the publisher role on the rule.
            { name: 'AUDIT_LOGS_INGESTION_ENDPOINT',    value: auditIngestion.outputs.logsIngestionEndpoint }
            { name: 'AUDIT_DCR_IMMUTABLE_ID',           value: auditIngestion.outputs.dataCollectionRuleImmutableId }
            { name: 'AUDIT_DCR_STREAM_NAME',            value: auditIngestion.outputs.streamName }
            // Settings snapshots (src/services/settingsBackup.ts). Not secrets: the
            // endpoint only answers a caller holding a data role on the container.
            { name: 'SETTINGS_BACKUP_BLOB_ENDPOINT',    value: settingsBackup.outputs.blobEndpoint }
            { name: 'SETTINGS_BACKUP_CONTAINER',        value: settingsBackup.outputs.containerName }
            { name: 'SETTINGS_BACKUP_RETENTION_DAYS',   value: string(settingsBackup.outputs.retentionDays) }
            { name: 'FUNCTIONS_EXTENSION_VERSION',      value: '~4' }
            { name: 'WEBSITE_NODE_DEFAULT_VERSION',     value: '~22' }
          ], searchByMeaningIndexEnv, defaultDenyEnv)
        }
      ]
      scale: {
        minReplicas: effectiveMinReplicas
        maxReplicas: 3
        rules: [
          {
            name: 'http-scaling'
            http: {
              metadata: {
                concurrentRequests: '20'
              }
            }
          }
        ]
      }
    }
  }
}

// ── Sync-only copy (syncCopy option, infra/sync-copy.bicep) ─────────────────
// Its identities are declared inside the module and never passed back here:
// the answering app above must not carry them (scripts/sync-identity-check.js).
// The module creates the sync tables this template doesn't and gives its
// storage identity roles on those tables alone.
module syncCopyApp 'sync-copy.bicep' = if (syncCopy) {
  name: '${appName}-sync-copy'
  dependsOn: [
    acrPullRoleAssignment
    globalDenyListTable
    userDenyListTable
    serviceSettingsTable
  ]
  params: {
    location: location
    appName: appName
    answeringAppName: containerAppName
    environmentId: cae.id
    registryServer: acr.properties.loginServer
    acrPullIdentityId: acrPullIdentity.id
    imageTag: imageTag
    storageAccountName: storageAccount.name
    tablesCreatedByCaller: ['GlobalDenyList', 'UserDenyList', 'serviceSettings']
    keyVaultName: keyVault.outputs.vaultName
    defaultDenyEnv: defaultDenyEnv
    // The sync copy holds neither session store key, so it can't check this
    // itself; refuse the deployment instead. sameKey compares the keys as the
    // code decodes them, so `AA…` and `aa…` count as the same key.
    indexGrantKey: (sameKey(mcpIndexGrantKey, mcpSessionHmacKey) || sameKey(mcpIndexGrantKey, mcpDataEncryptionKey)) ? fail('mcpIndexGrantKey must not be either session store key') : mcpIndexGrantKey
    tenantId: azureTenantId
    // The code refuses the registration people sign in through as a grant
    // registration (grantRegistration in src/services/indexGrants/config.ts);
    // the sync copy doesn't hold azureClientId, so refuse it here.
    grantClientId: toLower(trim(mcpIndexGrantClientId)) == toLower(trim(azureClientId)) ? fail('mcpIndexGrantClientId must be a separate registration, not azureClientId') : mcpIndexGrantClientId
    grantClientSecret: mcpIndexGrantClientSecret
    mailWindowDays: mcpIndexMailWindowDays
    dailyOperations: mcpIndexGrantDailyOperations
    writerUrl: mcpIndexWriterUrl
    writerAudience: mcpIndexWriterAudience
  }
}

// ── Let the Container App's system-assigned identity send audit rows ──────────
// Scoped to the audit DCR only, not the resource group or the workspace: the
// identity can upload to this one stream and read nothing.
resource auditDcrRef 'Microsoft.Insights/dataCollectionRules@2023-03-11' existing = {
  name: auditDcrName
}

resource auditPublisherRoleAssignment 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  scope: auditDcrRef
  name: guid(resourceGroup().id, auditDcrName, containerApp.id, monitoringMetricsPublisherRoleId)
  // Ordered after the DCR through containerApp, whose env reads the module's outputs.
  properties: {
    roleDefinitionId: subscriptionResourceId('Microsoft.Authorization/roleDefinitions', monitoringMetricsPublisherRoleId)
    principalId: containerApp.identity.principalId
    principalType: 'ServicePrincipal'
  }
}

// ── Outputs ────────────────────────────────────────────────────────────────────
output storageAccountName string = storageAccount.name
output acrLoginServer string = acr.properties.loginServer
output containerAppFqdn string = containerApp.properties.configuration.ingress.fqdn
output containerAppPrincipalId string = containerApp.identity.principalId
output acrPullIdentityId string = acrPullIdentity.id
output runtimeIdentityId string = runtimeIdentity.id
output keyVaultName string = keyVault.outputs.vaultName
output oauthRedirectUri string = oauthRedirectUri
output frontendUrl string = frontendUrl
output logAnalyticsWorkspaceName string = logAnalyticsWorkspace.name
output applicationInsightsName string = applicationInsights.name
output auditTableName string = auditIngestion.outputs.tableName
output auditDataCollectionRuleName string = auditIngestion.outputs.dataCollectionRuleName
output settingsBackupAccountName string = settingsBackup.outputs.accountName
