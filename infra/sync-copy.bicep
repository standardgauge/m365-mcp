// sync-copy.bicep — the sync-only copy of the server (docs/sync-copy.md).
//
// The same image as the answering app, run a second time with MCP_RUN_MODE=sync.
// In that mode the Functions host registers GET /health and nothing else: no
// MCP endpoint, tool, REST route, console, sign-in or installer.
//
// Deployed by main.bicep and container-app.bicep only when their syncCopy
// parameter is true, which it is not by default.
//
// What keeps it apart from the answering app:
//
//   - Its own user-assigned managed identity, declared here and nowhere else.
//     It is the identity a site-by-site Graph grant is later given to. The
//     answering app never carries it: scripts/sync-identity-check.js fails CI
//     if any other template references it, attaches any identity to the
//     answering app beyond its own two, or grants a Graph application
//     permission anywhere but to this identity. The template grants it
//     nothing; Graph permissions are granted by an administrator, site by
//     site, outside the template (docs/sync-copy.md).
//   - A second identity of its own for storage and the grant key, also
//     declared here and nowhere else, so the Graph identity never holds an
//     Azure data role and the storage identity never holds a Graph grant.
//     Its roles are on single tables, never the account: read on the tables
//     the copy only reads, read and write on the ones it writes, and none on
//     the session, MSAL cache or install nonce tables (sync-tables.json). On
//     the vault it reads two secrets, the grant key and the grant
//     registration's client secret, and not the vault.
//   - No ingress, so no address, public or internal. The probes reach the
//     container port directly.
//   - Two secrets, as Key Vault references: the index grant key, and the
//     client secret of the separate grant registration, which redeems a
//     grant's refresh token for a Mail.Read token. Not the answering app's
//     client secret and neither session store key.
//
// What it shares with the answering app: the image, the registry identity,
// and the default deny entries (src/services/denyList.ts), which
// the caller passes both apps from one value. The change feed reads through
// grants here, so this app's defaults are the ones that decide what a grant
// may read.

import { isHexKey } from 'key-checks.bicep'
import { indexUrlProblem } from 'index-address.bicep'

@description('Azure region.')
param location string

@description('Name prefix shared with the answering app. The identity is named <appName>-sync.')
param appName string

@description('Name of the answering Container App. This app is <answeringAppName>-sync and runs the same image repository.')
param answeringAppName string

@description('Container Apps environment the answering app runs in.')
param environmentId string

@description('Login server of the registry the image comes from.')
param registryServer string

@description('Resource id of the identity holding AcrPull on that registry, the same one the answering app pulls with.')
param acrPullIdentityId string

@description('Container image tag to deploy.')
param imageTag string

@description('The storage account holding the settings tables. The storage identity gets roles on single tables in it, never on the account.')
param storageAccountName string

@description('Tables on the sync list that the calling template already creates. This module creates the rest.')
param tablesCreatedByCaller array

@description('The Key Vault the answering app\'s secrets are in. The grant key is written to it, and the storage identity may read that one secret.')
param keyVaultName string

@secure()
@description('MCP_INDEX_GRANT_KEY: 64 hex characters, not either session store key. Encrypts the grant store and the change feed\'s cursors.')
param indexGrantKey string

@description('AZURE_TENANT_ID: the tenant grants are kept under and redeemed in.')
param tenantId string

@description('MCP_INDEX_GRANT_CLIENT_ID: the separate grant registration (docs/index-grants.md). The caller refuses the one people sign in through.')
param grantClientId string

@secure()
@description('MCP_INDEX_GRANT_CLIENT_SECRET: the grant registration\'s client secret. Written to Key Vault; only the storage identity may read it.')
param grantClientSecret string

@description('MCP_INDEX_MAIL_WINDOW_DAYS: how many days of mail a grant may read, 1 to 3650. No default (docs/index-grants.md).')
param mailWindowDays int

@description('MCP_INDEX_GRANT_DAILY_OPERATIONS: sync operations one grant may run in a UTC day. 0 leaves it unset, so the code\'s default applies.')
param dailyOperations int = 0

@description('MCP_INDEX_WRITER_URL: the index writer\'s base URL, https, at a private address. Empty, with writerAudience empty too, sets none of the writer settings (docs/index-sync.md).')
param writerUrl string = ''

@description('MCP_INDEX_WRITER_AUDIENCE: the Entra audience the index writer checks tokens against. Needed with writerUrl.')
param writerAudience string = ''

@description('The default deny entries the answering app carries, as Container App env entries (name and value), from the settings src/services/denyList.ts reads its defaults from. Pass the same value the answering app gets; src/__tests__/syncCopyDefaultsInvariant.test.ts holds the two equal.')
param defaultDenyEnv array

// Same probes as the answering app: GET /health on the container port.
var probes = loadJsonContent('probes.json')

var syncAppName = '${answeringAppName}-sync'

// The tables the sync copy may open and what it may do in each. The same list
// is src/services/syncTables.ts, which refuses any other table at runtime;
// scripts/sync-identity-check.js and syncTables.test.ts hold the three together.
var syncTables = loadJsonContent('sync-tables.json')
var readTables = syncTables.read
var readWriteTables = syncTables.readWrite
var allTables = concat(readTables, readWriteTables)

// Storage Table Data Reader and Contributor, and Key Vault Secrets User.
var tableReaderRoleId = '76199698-9eea-4c19-bc75-cec21354c6b6'
var tableContributorRoleId = '0a9a7e1f-b9d0-4cc4-a60d-0319b160aaa3'
var keyVaultSecretsUserRoleId = '4633458b-17de-408a-b874-0445c86b69e6'

// ── The sync copy's own identity ──────────────────────────────────────────────
resource syncIdentity 'Microsoft.ManagedIdentity/userAssignedIdentities@2023-01-31' = {
  name: '${appName}-sync'
  location: location
}

// ── Its storage identity: single tables and the grant key, nothing else ──────
resource syncStorageIdentity 'Microsoft.ManagedIdentity/userAssignedIdentities@2023-01-31' = {
  name: '${appName}-sync-storage'
  location: location
}

resource storageAccount 'Microsoft.Storage/storageAccounts@2023-01-01' existing = {
  name: storageAccountName
}

resource tableService 'Microsoft.Storage/storageAccounts/tableServices@2023-01-01' existing = {
  parent: storageAccount
  name: 'default'
}

// The tables are created here, by the template, because a role on one table
// can't create it: in sync mode the code never calls createTable
// (src/services/storageClient.ts).
resource createdTables 'Microsoft.Storage/storageAccounts/tableServices/tables@2023-01-01' = [for name in filter(allTables, t => !contains(tablesCreatedByCaller, t)): {
  parent: tableService
  name: name
}]

resource readTableRefs 'Microsoft.Storage/storageAccounts/tableServices/tables@2023-01-01' existing = [for name in readTables: {
  parent: tableService
  name: name
}]

resource readWriteTableRefs 'Microsoft.Storage/storageAccounts/tableServices/tables@2023-01-01' existing = [for name in readWriteTables: {
  parent: tableService
  name: name
}]

resource readRoles 'Microsoft.Authorization/roleAssignments@2022-04-01' = [for (name, i) in readTables: {
  scope: readTableRefs[i]
  name: guid(readTableRefs[i].id, syncStorageIdentity.id, tableReaderRoleId)
  dependsOn: [
    createdTables
  ]
  properties: {
    roleDefinitionId: subscriptionResourceId('Microsoft.Authorization/roleDefinitions', tableReaderRoleId)
    principalId: syncStorageIdentity.properties.principalId
    principalType: 'ServicePrincipal'
  }
}]

resource readWriteRoles 'Microsoft.Authorization/roleAssignments@2022-04-01' = [for (name, i) in readWriteTables: {
  scope: readWriteTableRefs[i]
  name: guid(readWriteTableRefs[i].id, syncStorageIdentity.id, tableContributorRoleId)
  dependsOn: [
    createdTables
  ]
  properties: {
    roleDefinitionId: subscriptionResourceId('Microsoft.Authorization/roleDefinitions', tableContributorRoleId)
    principalId: syncStorageIdentity.properties.principalId
    principalType: 'ServicePrincipal'
  }
}]

// ── The grant key, and a role on that one secret ──────────────────────────────
resource vault 'Microsoft.KeyVault/vaults@2023-07-01' existing = {
  name: keyVaultName
}

resource grantKeySecret 'Microsoft.KeyVault/vaults/secrets@2023-07-01' = {
  // checkov:skip=CKV_AZURE_41: the key has no natural expiry; rotating it ends every grant and cursor (docs/index-grants.md).
  parent: vault
  name: 'mcp-index-grant-key'
  properties: {
    value: isHexKey(indexGrantKey) ? indexGrantKey : fail('syncCopy needs mcpIndexGrantKey: 64 hex characters, not either session store key')
    contentType: 'text/plain'
  }
}

resource grantClientSecretSecret 'Microsoft.KeyVault/vaults/secrets@2023-07-01' = {
  // checkov:skip=CKV_AZURE_41: the expiry is the registration's, set in Entra; rotate it there and redeploy (docs/index-grants.md).
  parent: vault
  name: 'mcp-index-grant-client-secret'
  properties: {
    value: empty(trim(grantClientSecret)) ? fail('syncCopy needs mcpIndexGrantClientSecret: the grant registration\'s client secret') : grantClientSecret
    contentType: 'text/plain'
  }
}

resource grantKeyReaderRole 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  scope: grantKeySecret
  name: guid(grantKeySecret.id, syncStorageIdentity.id, keyVaultSecretsUserRoleId)
  properties: {
    roleDefinitionId: subscriptionResourceId('Microsoft.Authorization/roleDefinitions', keyVaultSecretsUserRoleId)
    principalId: syncStorageIdentity.properties.principalId
    principalType: 'ServicePrincipal'
  }
}

resource grantClientSecretReaderRole 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  scope: grantClientSecretSecret
  name: guid(grantClientSecretSecret.id, syncStorageIdentity.id, keyVaultSecretsUserRoleId)
  properties: {
    roleDefinitionId: subscriptionResourceId('Microsoft.Authorization/roleDefinitions', keyVaultSecretsUserRoleId)
    principalId: syncStorageIdentity.properties.principalId
    principalType: 'ServicePrincipal'
  }
}

// The grant settings that aren't secrets. openGrantForSync refuses every open
// as `misconfigured` without them, and the image refuses to start without
// them (src/startup/checkKeys.ts), so the deployment refuses them first.
var grantClientIdValue = empty(trim(grantClientId)) ? fail('syncCopy needs mcpIndexGrantClientId: the grant registration\'s client id') : trim(grantClientId)
var mailWindowValue = (mailWindowDays >= 1 && mailWindowDays <= 3650) ? string(mailWindowDays) : fail('syncCopy needs mcpIndexMailWindowDays: a whole number of days from 1 to 3650')
var dailyOperationsEnv = dailyOperations > 0 ? [
  { name: 'MCP_INDEX_GRANT_DAILY_OPERATIONS', value: string(dailyOperations) }
] : []

// The sync loop's writer settings, only when given (docs/index-sync.md). The
// image refuses to start with the loop on and a writer URL it won't call, so
// the deployment refuses that URL first, wherever a template can tell
// (infra/index-address.bicep). The loop calls the writer as this app's own
// identity, the one the index lets in, so the client id is that identity's and
// not a parameter: an identity this app doesn't carry couldn't get a token.
var writerEnv = (empty(trim(writerUrl)) && empty(trim(writerAudience))) ? [] : [
  { name: 'MCP_INDEX_WRITER_URL',                value: empty(indexUrlProblem(writerUrl)) ? trim(writerUrl) : fail('mcpIndexWriterUrl ${indexUrlProblem(writerUrl)}') }
  { name: 'MCP_INDEX_WRITER_AUDIENCE',           value: empty(trim(writerAudience)) ? fail('mcpIndexWriterAudience is needed with mcpIndexWriterUrl') : trim(writerAudience) }
  { name: 'MCP_INDEX_WRITER_IDENTITY_CLIENT_ID', value: syncIdentity.properties.clientId }
]

// ── The sync copy ──────────────────────────────────────────────────────────────
resource syncApp 'Microsoft.App/containerApps@2023-05-01' = {
  name: syncAppName
  location: location
  // The app resolves its Key Vault reference while it is created, and its
  // first storage call follows, so every role exists first.
  dependsOn: [
    readRoles
    readWriteRoles
    grantKeyReaderRole
    grantClientSecretReaderRole
  ]
  identity: {
    type: 'UserAssigned'
    userAssignedIdentities: {
      '${acrPullIdentityId}': {}
      '${syncIdentity.id}': {}
      '${syncStorageIdentity.id}': {}
    }
  }
  properties: {
    managedEnvironmentId: environmentId
    configuration: {
      // No ingress block: the app gets no address at all.
      activeRevisionsMode: 'Single'
      registries: [
        {
          server: registryServer
          identity: acrPullIdentityId
        }
      ]
      // The grant key and the grant registration's client secret, nothing
      // else. References, read with the storage identity, so the values are
      // not Container App secrets.
      secrets: [
        {
          name: 'mcp-index-grant-key'
          keyVaultUrl: grantKeySecret.properties.secretUriWithVersion
          identity: syncStorageIdentity.id
        }
        {
          name: 'mcp-index-grant-client-secret'
          keyVaultUrl: grantClientSecretSecret.properties.secretUriWithVersion
          identity: syncStorageIdentity.id
        }
      ]
    }
    template: {
      containers: [
        {
          name: syncAppName
          image: '${registryServer}/${answeringAppName}:${imageTag}'
          resources: {
            cpu: json('0.5')
            memory: '1Gi'
          }
          probes: probes
          env: concat([
            { name: 'MCP_RUN_MODE',                value: 'sync' }
            // The image refuses to start in sync mode with index grants off
            // (threat review C10). This app exists only to fill the index from
            // grants, so deploying it, which syncCopy leaves off by default,
            // turns them on here. The answering app's own switch is separate.
            { name: 'MCP_INDEX_GRANTS_ENABLED',    value: 'true' }
            // The Functions host serves a landing page at / when no route
            // claims it. The answering app's console route does; here nothing
            // does, so turn the page off. The host then answers / with an
            // empty 204 and runs no function.
            { name: 'AzureWebJobsDisableHomepage', value: 'true' }
            // Not a secret: names an identity only this app can get tokens for.
            { name: 'SYNC_IDENTITY_CLIENT_ID',     value: syncIdentity.properties.clientId }
            { name: 'MCP_INDEX_GRANT_KEY',         secretRef: 'mcp-index-grant-key' }
            // The grant registration a grant's refresh token is redeemed with
            // (docs/index-grants.md), and how far back a grant may read.
            { name: 'AZURE_TENANT_ID',             value: tenantId }
            { name: 'MCP_INDEX_GRANT_CLIENT_ID',   value: grantClientIdValue }
            { name: 'MCP_INDEX_GRANT_CLIENT_SECRET', secretRef: 'mcp-index-grant-client-secret' }
            { name: 'MCP_INDEX_MAIL_WINDOW_DAYS',  value: mailWindowValue }
            // Table Storage over Entra auth, as the storage identity, which
            // holds roles on single tables only (src/services/storageClient.ts).
            { name: 'AZURE_STORAGE_TABLE_ENDPOINT', value: storageAccount.properties.primaryEndpoints.table }
            { name: 'AZURE_STORAGE_IDENTITY_CLIENT_ID', value: syncStorageIdentity.properties.clientId }
            { name: 'FUNCTIONS_EXTENSION_VERSION', value: '~4' }
            { name: 'WEBSITE_NODE_DEFAULT_VERSION', value: '~22' }
          ], dailyOperationsEnv, writerEnv, defaultDenyEnv)
        }
      ]
      // Exactly one replica, always running. With no ingress there is no
      // request to scale on.
      scale: {
        minReplicas: 1
        maxReplicas: 1
      }
    }
  }
}

// ── Outputs ────────────────────────────────────────────────────────────────────
// The administrator grants sites to this principal (docs/sync-copy.md).
output syncAppName string = syncApp.name
output identityPrincipalId string = syncIdentity.properties.principalId
output identityClientId string = syncIdentity.properties.clientId
