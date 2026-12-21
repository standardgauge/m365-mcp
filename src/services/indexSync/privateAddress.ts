/**
 * The sync copy calls the index at a private address and nowhere else
 * (docs/index-sync.md, "Where the index is").
 *
 * The index has no public address. A writer URL that resolves to a public
 * one means a mistyped setting, a hijacked name or a hostile DNS answer, and
 * the sync copy would hand an outside host its token and people's mail. So:
 *
 *  - the image refuses to start when the URL's host is a public address, or
 *    a name with any public address among its answers (checkWriterAddress);
 *  - every connection resolves the name again and refuses to connect when any
 *    answer is public (privateOnlyLookup), so a name that changes its answer
 *    after startup is refused at the next connection, not just at the next
 *    restart.
 *
 * Private means the ranges a virtual network uses: 10/8, 172.16/12,
 * 192.168/16, the shared range 100.64/10, and IPv6 unique local fc00::/7.
 * Loopback, link-local (which includes the instance metadata endpoint) and
 * everything else are refused.
 */

import { lookup as dnsLookup, type LookupAddress, type LookupAllOptions, type LookupOptions } from 'node:dns';
import { isIP } from 'node:net';

function v4Octets(ip: string): number[] | null {
  const parts = ip.split('.');
  if (parts.length !== 4) return null;
  const octets = parts.map((p) => (/^\d{1,3}$/.test(p) ? Number(p) : NaN));
  return octets.every((o) => o >= 0 && o <= 255) ? octets : null;
}

function isPrivateV4(ip: string): boolean {
  const o = v4Octets(ip);
  if (!o) return false;
  const [a, b] = o;
  return a === 10 || (a === 172 && b >= 16 && b <= 31) || (a === 192 && b === 168) || (a === 100 && b >= 64 && b <= 127);
}

/** Expand an IPv6 address to eight 16-bit groups, or null. Handles `::` and a trailing dotted IPv4 part. */
function v6Groups(ip: string): number[] | null {
  let text = ip.toLowerCase();
  const zone = text.indexOf('%');
  if (zone >= 0) text = text.slice(0, zone);
  const lastColon = text.lastIndexOf(':');
  const last = text.slice(lastColon + 1);
  if (last.includes('.')) {
    const o = v4Octets(last);
    if (!o) return null;
    text = `${text.slice(0, lastColon + 1)}${((o[0] << 8) | o[1]).toString(16)}:${((o[2] << 8) | o[3]).toString(16)}`;
  }
  const halves = text.split('::');
  if (halves.length > 2) return null;
  const parse = (s: string): number[] | null => {
    if (s === '') return [];
    const groups = s.split(':').map((g) => (/^[0-9a-f]{1,4}$/.test(g) ? parseInt(g, 16) : NaN));
    return groups.some((g) => Number.isNaN(g)) ? null : groups;
  };
  const head = parse(halves[0]);
  const rest = halves.length === 2 ? parse(halves[1]) : [];
  if (!head || !rest) return null;
  if (halves.length === 1) return head.length === 8 ? head : null;
  if (head.length + rest.length > 7) return null;
  return [...head, ...new Array<number>(8 - head.length - rest.length).fill(0), ...rest];
}

/** True when `ip` is an address in one of the private ranges above. Anything that isn't an address is false. */
export function isPrivateAddress(ip: string): boolean {
  const kind = isIP(ip);
  if (kind === 4) return isPrivateV4(ip);
  if (kind !== 6) return false;
  const g = v6Groups(ip);
  if (!g) return false;
  // IPv4-mapped (::ffff:a.b.c.d) is judged as the IPv4 address it carries.
  if (g.slice(0, 5).every((x) => x === 0) && g[5] === 0xffff) {
    return isPrivateV4(`${g[6] >> 8}.${g[6] & 0xff}.${g[7] >> 8}.${g[7] & 0xff}`);
  }
  return (g[0] & 0xfe00) === 0xfc00;
}

/**
 * For a URL's hostname: a problem when it is an address and not a private
 * one, otherwise null. A name is left to the resolver checks.
 */
export function privateLiteralProblem(hostname: string): string | null {
  const bare = hostname.startsWith('[') && hostname.endsWith(']') ? hostname.slice(1, -1) : hostname;
  if (isIP(bare) === 0) return null;
  return isPrivateAddress(bare) ? null : `${bare} is not a private address; the index is reached only at a private one`;
}

export class PublicAddressError extends Error {
  readonly code = 'EPUBLICADDRESS';
  constructor(host: string) {
    super(`${host} resolves to an address that is not private; refusing to connect`);
    this.name = 'PublicAddressError';
  }
}

export type Resolver = (host: string) => Promise<LookupAddress[]>;

const systemResolver: Resolver = (host) =>
  new Promise((resolve, reject) => {
    dnsLookup(host, { all: true, verbatim: true }, (err, addresses) => (err ? reject(err) : resolve(addresses)));
  });

/**
 * Resolve the writer's host and throw unless every answer is private. A
 * private address literal passes without a lookup; a public one throws.
 */
export async function checkWriterAddress(url: URL, resolve: Resolver = systemResolver): Promise<string[]> {
  const host = url.hostname.startsWith('[') ? url.hostname.slice(1, -1) : url.hostname;
  if (isIP(host) !== 0) {
    if (!isPrivateAddress(host)) throw new PublicAddressError(host);
    return [host];
  }
  const answers = await resolve(host);
  if (answers.length === 0 || answers.some((a) => !isPrivateAddress(a.address))) throw new PublicAddressError(host);
  return answers.map((a) => a.address);
}

type LookupCallback = (err: NodeJS.ErrnoException | null, address: string | LookupAddress[], family?: number) => void;

/**
 * A `lookup` for an https Agent: resolves the name and refuses the connection
 * unless every answer is private. Node calls it for names only; an address
 * literal never reaches it, which is why the settings check refuses a public
 * literal up front.
 */
export function privateOnlyLookup(
  hostname: string,
  options: LookupOptions | LookupAllOptions | number | undefined,
  callback: LookupCallback,
  resolve: Resolver = systemResolver,
): void {
  const wantAll = typeof options === 'object' && options !== null && options.all === true;
  resolve(hostname).then(
    (answers) => {
      if (answers.length === 0 || answers.some((a) => !isPrivateAddress(a.address))) {
        callback(new PublicAddressError(hostname), wantAll ? [] : '');
        return;
      }
      if (wantAll) callback(null, answers);
      else callback(null, answers[0].address, answers[0].family);
    },
    (err: NodeJS.ErrnoException) => callback(err, wantAll ? [] : ''),
  );
}
