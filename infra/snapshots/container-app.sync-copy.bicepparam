// The sync-only copy beside the answering app (docs/sync-copy.md).
// Evaluated offline by scripts/bicep-snapshots.sh; see infra/snapshots/README.md.
// scripts/sync-identity-check.js reads the snapshot.
using '../container-app.bicep'

param azureClientId = '00000000-0000-0000-0000-00000000c11e'
param azureClientSecret = 'placeholder-not-a-secret'
param azureTenantId = '00000000-0000-0000-0000-000000007e17'
param mcpSessionHmacKey = 'placeholder-not-a-secret'
param mcpDataEncryptionKey = 'placeholder-not-a-secret'
param storageAccountName = 'stexample'
param oauthRedirectUri = 'https://mcp.example.com/api/auth/callback'
param frontendUrl = 'https://mcp.example.com/'
param syncCopy = true
param mcpIndexGrantKey = 'placeholder-grant-key-not-a-secret'
