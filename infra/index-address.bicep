// How the templates check an index address, written once so a test can
// evaluate exactly what they deploy with (docs/index-sync.md, "Where the index
// is"). The image checks the sync copy's writer URL when it starts
// (src/services/indexSync/config.ts, src/services/indexSync/privateAddress.ts):
// https, no user info, query or fragment, and a host that is a private address
// or a name every answer of which is private. A template can't resolve a name,
// so a name passes here and the image resolves it at startup and on every
// connection. Everything else the image would refuse is refused here first, at
// deployment, instead of as a copy that won't start.
//
// The check is never looser than the image's: src/__tests__/indexAddress.test.ts
// runs every case in infra/snapshots/index-address.bicepparam through the
// image's own check and fails if this one accepts a URL that one refuses. It is
// stricter in two places, both spelt out there: an IPv4 address must be written
// as four plain decimal numbers, and an IPv6 address must be in fc00::/7 as
// written, so an IPv4-mapped form is refused rather than decoded.
//
// Private means what the image says it means: 10/8, 172.16/12, 192.168/16,
// 100.64/10 and fc00::/7.

func onlyChars(s string, allowed string) bool => empty(filter(range(0, length(s)), i => !contains(allowed, substring(s, i, 1))))

func isDigits(s string) bool => !empty(s) && onlyChars(s, '0123456789')

// After the scheme, up to the first slash or backslash (the URL parser treats
// both alike in an https URL).
func authority(rest string) string => split(split(rest, '/')[0], '\\')[0]

func host(authority string) string => startsWith(authority, '[') ? (contains(authority, ']') ? substring(authority, 0, indexOf(authority, ']') + 1) : authority) : split(authority, ':')[0]

// The label the URL parser looks at to decide a host is an IPv4 address: the
// last, or the one before a trailing dot.
func lastLabel(labels array) string => (length(labels) > 1 && empty(last(labels))) ? labels[length(labels) - 2] : last(labels)

// The URL parser reads a host as an IPv4 address when its last label is a
// number, decimal or 0x hex, and then rewrites forms such as 010.1 or
// 0xa.0.0.1. This check doesn't follow the rewrite: such a host must be four
// plain decimal numbers or it is refused.
func looksIPv4(h string) bool => isDigits(lastLabel(split(h, '.'))) || (startsWith(toLower(lastLabel(split(h, '.'))), '0x') && onlyChars(substring(toLower(lastLabel(split(h, '.'))), 2), '0123456789abcdef'))

// Each label as a number, or 999 for one that isn't a plain decimal 0 to 255
// (empty, too long, a leading zero, not digits). Never calls int() on anything
// that isn't digits.
func octet(label string) int => (isDigits(label) && length(label) <= 3 && (label == '0' || !startsWith(label, '0'))) ? int(label) : 999

func octets(h string) array => map(split(h, '.'), l => octet(l))

func isPlainIPv4(h string) bool => length(split(h, '.')) == 4 && empty(filter(octets(h), o => o > 255))

func isPrivateIPv4(o array) bool => o[0] == 10 || (o[0] == 172 && o[1] >= 16 && o[1] <= 31) || (o[0] == 192 && o[1] == 168) || (o[0] == 100 && o[1] >= 64 && o[1] <= 127)

// What is inside the brackets of an IPv6 host, lower-cased.
func ipv6Text(bracketed string) string => toLower(substring(bracketed, 1, max(length(bracketed) - 2, 0)))

// fc00::/7: a first group of four hex digits beginning fc or fd.
func isUniqueLocal(bracketed string) bool => length(split(ipv6Text(bracketed), ':')[0]) == 4 && (startsWith(ipv6Text(bracketed), 'fc') || startsWith(ipv6Text(bracketed), 'fd')) && onlyChars(split(ipv6Text(bracketed), ':')[0], '0123456789abcdef')

func hostProblem(h string) string => empty(h) ? 'has no host' : startsWith(h, '[') ? ((endsWith(h, ']') && length(h) > 2 && isUniqueLocal(h)) ? '' : '${h} is not a private address; the index is reached only at a private one, and an IPv6 address must be in fc00::/7') : !looksIPv4(h) ? '' : !isPlainIPv4(h) ? '${h} must be written as four decimal numbers from 0 to 255' : isPrivateIPv4(octets(h)) ? '' : '${h} is not a private address; the index is reached only at a private one'

@export()
@description('Empty when the index URL passes every check a template can make, otherwise what is wrong with it. Trimmed first, as the image reads it.')
func indexUrlProblem(url string) string => empty(trim(url)) ? 'is not set' : !startsWith(toLower(trim(url)), 'https://') ? 'must be https' : (contains(trim(url), '?') || contains(trim(url), '#') || contains(authority(substring(trim(url), 8)), '@')) ? 'must carry no user info, query or fragment' : hostProblem(host(authority(substring(trim(url), 8))))
