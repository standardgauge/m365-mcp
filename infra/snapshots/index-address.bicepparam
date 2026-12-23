// The cases infra/index-address.bicep is held to; see infra/snapshots/index-address.bicep.
// src/__tests__/indexAddress.test.ts also runs each through the image's own check.
using 'index-address.bicep'

param urlCases = [
  { label: 'a name', url: 'https://index.example.com', want: true }
  { label: 'a name with a port and path', url: 'https://index.example.com:8443/v1', want: true }
  { label: 'surrounding whitespace', url: '  https://index.example.com/ ', want: true }
  { label: 'upper-case scheme', url: 'HTTPS://index.example.com', want: true }
  { label: '10/8', url: 'https://10.1.2.3', want: true }
  { label: '172.16/12, low end', url: 'https://172.16.0.1', want: true }
  { label: '172.16/12, high end', url: 'https://172.31.255.254', want: true }
  { label: '192.168/16', url: 'https://192.168.0.10:8443/', want: true }
  { label: '100.64/10, low end', url: 'https://100.64.0.1', want: true }
  { label: '100.64/10, high end', url: 'https://100.127.255.255', want: true }
  { label: 'unique local fc', url: 'https://[fc00::1]', want: true }
  { label: 'unique local fd, upper case, with port', url: 'https://[FD12:3456::1]:8443/', want: true }
  { label: 'the highest port', url: 'https://index.example.com:65535', want: true }
  { label: 'an empty port', url: 'https://index.example.com:/', want: true }
  { label: 'a port after an IPv4 address', url: 'https://10.1.2.3:8443', want: true }
  { label: 'unique local, written out in full', url: 'https://[fd00:0:0:0:0:0:0:1]', want: true }
  { label: 'empty', url: '', want: false }
  { label: 'whitespace only', url: '   ', want: false }
  { label: 'http', url: 'http://10.1.2.3', want: false }
  { label: 'no scheme', url: 'index.example.com', want: false }
  { label: 'user info', url: 'https://user:pass@index.example.com', want: false }
  { label: 'query', url: 'https://index.example.com/?a=1', want: false }
  { label: 'fragment', url: 'https://index.example.com/#a', want: false }
  { label: 'no host', url: 'https://', want: false }
  { label: 'public IPv4', url: 'https://203.0.113.10', want: false }
  { label: 'just below 172.16/12', url: 'https://172.15.255.255', want: false }
  { label: 'just above 172.16/12', url: 'https://172.32.0.1', want: false }
  { label: 'just above 100.64/10', url: 'https://100.128.0.1', want: false }
  { label: 'loopback', url: 'https://127.0.0.1', want: false }
  { label: 'link-local, the metadata endpoint', url: 'https://169.254.169.254', want: false }
  { label: 'unspecified', url: 'https://0.0.0.0', want: false }
  { label: 'an octet over 255', url: 'https://10.0.0.256', want: false }
  { label: 'three parts', url: 'https://10.1.2', want: false }
  { label: 'leading zero', url: 'https://010.1.2.3', want: false }
  { label: 'one number', url: 'https://167772161', want: false }
  { label: 'hex last label', url: 'https://index.0x1', want: false }
  { label: 'IPv6 loopback', url: 'https://[::1]', want: false }
  { label: 'IPv6 link-local', url: 'https://[fe80::1]', want: false }
  { label: 'IPv6 public', url: 'https://[2001:db8::1]', want: false }
  { label: 'IPv6 short first group', url: 'https://[fc0::1]', want: false }
  { label: 'IPv4-mapped, private', url: 'https://[::ffff:10.0.0.1]', want: false }
  { label: 'IPv4-mapped, public', url: 'https://[::ffff:203.0.113.10]', want: false }
  { label: 'text after the closing bracket', url: 'https://[fc00::1]garbage', want: false }
  { label: 'text after the port of an IPv6 address', url: 'https://[fc00::1]:8443x', want: false }
  { label: 'a port that is not a number', url: 'https://index.example.com:notaport', want: false }
  { label: 'a port over 65535', url: 'https://index.example.com:99999', want: false }
  { label: 'a port one over 65535', url: 'https://10.1.2.3:65536', want: false }
  { label: 'a second colon', url: 'https://10.1.2.3:443:443', want: false }
  { label: 'unbracketed IPv6', url: 'https://fc00::1', want: false }
  { label: 'IPv6 with a group that is not hex', url: 'https://[fc00:zzzz::1]', want: false }
  { label: 'IPv6 with two ::', url: 'https://[fc00::1::2]', want: false }
  { label: 'IPv6 with nine groups', url: 'https://[fc00:1:2:3:4:5:6:7:8]', want: false }
  { label: 'IPv6 with a group over four digits', url: 'https://[fc00:12345::1]', want: false }
  { label: 'IPv6 with a zone', url: 'https://[fc00::1%25eth0]', want: false }
  { label: 'unclosed bracket', url: 'https://[fc00::1', want: false }
  { label: 'a space in the name', url: 'https://index example.com', want: false }
  { label: 'a caret in the name', url: 'https://index^.example.com', want: false }
  { label: 'a hyphen or underscore at either end of a label', url: 'https://-index_.example-.com', want: true }
  { label: 'a label with -- that is not xn--', url: 'https://ab--index.example.com', want: true }
  { label: 'a bare xn-- label', url: 'https://xn--', want: false }
  { label: 'a malformed punycode label', url: 'https://xn--zz.example.com', want: false }
  { label: 'a malformed punycode label in the middle', url: 'https://index.xn--a.example.com', want: false }
  { label: 'a malformed punycode label in capitals', url: 'https://XN--ABC.example.com', want: false }
  { label: 'a well-formed punycode label', url: 'https://xn--ls8h.example.com', want: false }
  { label: 'unique local ending in a double colon', url: 'https://[fc00::]', want: true }
  { label: 'a name with an underscore', url: 'https://index_1.example.com', want: true }
  { label: 'an empty port with no path', url: 'https://index.example.com:', want: true }
  { label: 'a signed port', url: 'https://index.example.com:+443', want: false }
  { label: 'a port on an IPv4 host that is not a number', url: 'https://10.1.2.3:x', want: false }
  { label: 'unbracketed IPv6 with a path', url: 'https://fd12:3456::1/v1', want: false }
  { label: 'IPv6 with too few groups', url: 'https://[fc00:1]', want: false }
  { label: 'IPv6 with three colons in a row', url: 'https://[fc00:::1]', want: false }
  { label: 'a port with leading zeros', url: 'https://index.example.com:008443', want: false }
  { label: 'a percent-encoded name', url: 'https://index%2eexample.com', want: false }
  { label: 'a non-ASCII name', url: 'https://índex.example.com', want: false }
  { label: 'a symbol the parser keeps', url: 'https://in*dex.example.com', want: false }
]
