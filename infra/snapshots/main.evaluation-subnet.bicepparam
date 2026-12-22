// The zone-redundant option with the evaluation machine subnet.
// Evaluated offline by scripts/bicep-snapshots.sh; see infra/snapshots/README.md.
using '../main.bicep'

param azureClientId = '00000000-0000-0000-0000-00000000c11e'
param azureClientSecret = 'placeholder-not-a-secret'
param azureTenantId = '00000000-0000-0000-0000-000000007e17'
param mcpSessionHmacKey = 'placeholder-not-a-secret'
param mcpDataEncryptionKey = 'placeholder-not-a-secret'
param zoneRedundant = true
param companionEvaluationSubnet = true
