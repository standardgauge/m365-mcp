// The sync-only copy with the index settings given (docs/index-sync.md, docs/search-by-meaning.md).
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
param mcpIndexGrantKey = '0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef' // placeholder, not a secret
param mcpIndexGrantClientId = '00000000-0000-0000-0000-00000000960e'
param mcpIndexGrantClientSecret = 'placeholder-not-a-secret'
param mcpIndexMailWindowDays = 365
param searchByMeaningIndexUrl = 'https://index-api.example.com'
param searchByMeaningIndexAudience = 'api://00000000-0000-0000-0000-0000000001de'
param mcpIndexWriterUrl = 'https://10.40.4.10:8443'
param mcpIndexWriterAudience = 'api://00000000-0000-0000-0000-00000000917e'
