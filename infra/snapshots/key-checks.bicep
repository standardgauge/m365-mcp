// Evaluates infra/key-checks.bicep, the functions the templates check
// application keys with, over the cases in key-checks.bicepparam. Deploys
// nothing. src/__tests__/keyChecks.test.ts reads the snapshot's outputs.
import { isHexKey, sameKey } from '../key-checks.bicep'

@description('Values isHexKey must accept (want true) or refuse (want false).')
param hexCases array

@description('Pairs sameKey must call the same key (want true) or different keys (want false).')
param sameCases array

output hexResults array = map(hexCases, c => { label: c.label, want: c.want, got: isHexKey(c.key) })
output sameResults array = map(sameCases, c => { label: c.label, want: c.want, got: sameKey(c.a, c.b) })
