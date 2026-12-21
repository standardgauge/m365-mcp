// The cases infra/key-checks.bicep is held to; see infra/snapshots/key-checks.bicep.
// Every key here is a placeholder, not a secret.
using 'key-checks.bicep'

param hexCases = [
  { label: 'lower-case hex', key: '0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef', want: true }
  { label: 'upper-case hex', key: '0123456789ABCDEF0123456789ABCDEF0123456789ABCDEF0123456789ABCDEF', want: true }
  { label: 'surrounding whitespace', key: '  0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef\n', want: true }
  { label: 'empty', key: '', want: false }
  { label: 'whitespace only', key: '   ', want: false }
  { label: 'not hex at all', key: 'foo', want: false }
  { label: 'short (31 bytes)', key: '0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcd', want: false }
  { label: 'odd length (65 chars)', key: '0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdefa', want: false }
  { label: 'long (33 bytes)', key: '0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdefab', want: false }
  { label: 'one non-hex character', key: '0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdeg', want: false }
  { label: 'interior space', key: '0123456789abcdef0123456789abcdef 123456789abcdef0123456789abcdef', want: false }
  { label: 'the old placeholder', key: 'placeholder-grant-key-not-a-secret', want: false }
]

param sameCases = [
  { label: 'identical', a: '0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef', b: '0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef', want: true }
  { label: 'differ only in case', a: '0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef', b: '0123456789ABCDEF0123456789ABCDEF0123456789ABCDEF0123456789ABCDEF', want: true }
  { label: 'differ only in surrounding whitespace', a: ' 0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef ', b: '0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef', want: true }
  { label: 'differ in case and whitespace', a: '0123456789ABCDEF0123456789ABCDEF0123456789ABCDEF0123456789ABCDEF\n', b: ' 0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef', want: true }
  { label: 'different keys', a: '0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef', b: 'fedcba9876543210fedcba9876543210fedcba9876543210fedcba9876543210', want: false }
]
