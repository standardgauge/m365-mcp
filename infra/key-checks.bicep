// How the templates check an application key, written once so a test can
// evaluate exactly what they deploy with. A key is read the way the code reads
// it (src/services/credentialCrypto.ts, src/services/indexGrants/config.ts):
// trimmed, hex in either case. So `AA…` and ` aa… ` are the same 32 bytes.
//
// bicep snapshot leaves a @secure() parameter unknown, so a template's own
// snapshot can't show these checks refusing anything. infra/snapshots/key-checks
// runs them over fixed cases instead, and src/__tests__/keyChecks.test.ts reads
// the results.

@export()
@description('The key as the code decodes it: trimmed and lower-cased.')
func normalizedKey(key string) string => toLower(trim(key))

@export()
@description('True when the key is 32 bytes as 64 hex characters, as the code reads it.')
func isHexKey(key string) bool => length(normalizedKey(key)) == 64 && empty(filter(range(0, length(normalizedKey(key))), i => !contains('0123456789abcdef', substring(normalizedKey(key), i, 1))))

@export()
@description('True when the two values decode to the same key.')
func sameKey(a string, b string) bool => normalizedKey(a) == normalizedKey(b)
