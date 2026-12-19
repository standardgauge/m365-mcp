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
//     permission anywhere but to this identity.
//   - No ingress, so no address, public or internal. The probes reach the
//     container port directly.
//   - No secrets: no client secret, no session or data key, no storage or
//     Key Vault access. Nothing in sync mode uses them.
//
// The template grants this identity nothing. Graph permissions are granted by
// an administrator, site by site, outside the template (docs/sync-copy.md).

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

// Same probes as the answering app: GET /health on the container port.
var probes = loadJsonContent('probes.json')

var syncAppName = '${answeringAppName}-sync'

// ── The sync copy's own identity ──────────────────────────────────────────────
resource syncIdentity 'Microsoft.ManagedIdentity/userAssignedIdentities@2023-01-31' = {
  name: '${appName}-sync'
  location: location
}

// ── The sync copy ──────────────────────────────────────────────────────────────
resource syncApp 'Microsoft.App/containerApps@2023-05-01' = {
  name: syncAppName
  location: location
  identity: {
    type: 'UserAssigned'
    userAssignedIdentities: {
      '${acrPullIdentityId}': {}
      '${syncIdentity.id}': {}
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
          env: [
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
            { name: 'FUNCTIONS_EXTENSION_VERSION', value: '~4' }
            { name: 'WEBSITE_NODE_DEFAULT_VERSION', value: '~22' }
          ]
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
