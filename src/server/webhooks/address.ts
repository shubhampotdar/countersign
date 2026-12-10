/**
 * Where a webhook may send (D19). Unless the operator allows it, a target
 * that is or resolves to anything but a global unicast address (one in no
 * special-purpose range, below) is refused, so a workspace owner cannot use webhooks to
 * reach the server's own network. The address is resolved once and the
 * connection is made to that address, so a name cannot resolve to a public
 * address for the check and a private one for the request.
 */
import { lookup } from 'node:dns/promises';
import { BlockList, isIP } from 'node:net';

export interface SpecialRange {
  family: 'ipv4' | 'ipv6';
  address: string;
  prefix: number;
  /** an address inside it other than the first, for the tests */
  inside: string;
  name: string;
}

/**
 * Every range in IANA's IPv4 and IPv6 special-purpose address registries,
 * whatever each says of being globally reachable, and multicast: a webhook
 * reaches none of them. IPv6 is held to global unicast (2000::/3) besides, so
 * what is outside it (site-local fec0::/10, ranges not yet given out) needs no
 * row. Forms that carry an IPv4 address (::ffff:0:0/96, 64:ff9b::/96) are
 * judged as that address, below, and have no row either.
 */
export const SPECIAL_PURPOSE: readonly SpecialRange[] = [
  { family: 'ipv4', address: '0.0.0.0', prefix: 8, inside: '0.1.2.3', name: 'this network' },
  { family: 'ipv4', address: '10.0.0.0', prefix: 8, inside: '10.1.2.3', name: 'private' },
  {
    family: 'ipv4',
    address: '100.64.0.0',
    prefix: 10,
    inside: '100.100.1.1',
    name: 'shared address space (carrier-grade NAT)',
  },
  { family: 'ipv4', address: '127.0.0.0', prefix: 8, inside: '127.0.0.1', name: 'loopback' },
  {
    family: 'ipv4',
    address: '169.254.0.0',
    prefix: 16,
    inside: '169.254.169.254',
    name: 'link-local, cloud metadata',
  },
  { family: 'ipv4', address: '172.16.0.0', prefix: 12, inside: '172.31.255.1', name: 'private' },
  {
    family: 'ipv4',
    address: '192.0.0.0',
    prefix: 24,
    inside: '192.0.0.170',
    name: 'IETF protocol assignments',
  },
  {
    family: 'ipv4',
    address: '192.0.2.0',
    prefix: 24,
    inside: '192.0.2.1',
    name: 'documentation (TEST-NET-1)',
  },
  { family: 'ipv4', address: '192.31.196.0', prefix: 24, inside: '192.31.196.1', name: 'AS112' },
  { family: 'ipv4', address: '192.52.193.0', prefix: 24, inside: '192.52.193.1', name: 'AMT' },
  {
    family: 'ipv4',
    address: '192.88.99.0',
    prefix: 24,
    inside: '192.88.99.1',
    name: 'deprecated 6to4 relay anycast',
  },
  { family: 'ipv4', address: '192.168.0.0', prefix: 16, inside: '192.168.1.1', name: 'private' },
  {
    family: 'ipv4',
    address: '192.175.48.0',
    prefix: 24,
    inside: '192.175.48.1',
    name: 'direct delegation AS112',
  },
  {
    family: 'ipv4',
    address: '198.18.0.0',
    prefix: 15,
    inside: '198.19.255.1',
    name: 'benchmarking',
  },
  {
    family: 'ipv4',
    address: '198.51.100.0',
    prefix: 24,
    inside: '198.51.100.1',
    name: 'documentation (TEST-NET-2)',
  },
  {
    family: 'ipv4',
    address: '203.0.113.0',
    prefix: 24,
    inside: '203.0.113.1',
    name: 'documentation (TEST-NET-3)',
  },
  { family: 'ipv4', address: '224.0.0.0', prefix: 4, inside: '239.255.255.250', name: 'multicast' },
  {
    family: 'ipv4',
    address: '240.0.0.0',
    prefix: 4,
    inside: '255.255.255.255',
    name: 'reserved, and limited broadcast',
  },
  { family: 'ipv6', address: '::', prefix: 128, inside: '::', name: 'unspecified' },
  { family: 'ipv6', address: '::1', prefix: 128, inside: '::1', name: 'loopback' },
  {
    family: 'ipv6',
    address: '64:ff9b:1::',
    prefix: 48,
    inside: '64:ff9b:1::808:808',
    name: 'local-use NAT64: reaches whatever its gateway does',
  },
  { family: 'ipv6', address: '100::', prefix: 64, inside: '100::1', name: 'discard-only' },
  {
    family: 'ipv6',
    address: '100:0:0:1::',
    prefix: 64,
    inside: '100:0:0:1::1',
    name: 'dummy prefix',
  },
  {
    family: 'ipv6',
    address: '2001::',
    prefix: 23,
    inside: '2001:1::1',
    name: 'IETF protocol assignments, Teredo among them',
  },
  {
    family: 'ipv6',
    address: '2001:db8::',
    prefix: 32,
    inside: '2001:db8::1',
    name: 'documentation',
  },
  {
    family: 'ipv6',
    address: '2002::',
    prefix: 16,
    inside: '2002:808:808::1',
    name: '6to4: a tunnel to any IPv4 address',
  },
  {
    family: 'ipv6',
    address: '2620:4f:8000::',
    prefix: 48,
    inside: '2620:4f:8000::1',
    name: 'direct delegation AS112',
  },
  { family: 'ipv6', address: '3fff::', prefix: 20, inside: '3fff:fff::1', name: 'documentation' },
  {
    family: 'ipv6',
    address: '5f00::',
    prefix: 16,
    inside: '5f00::1',
    name: 'segment routing (SRv6) SIDs',
  },
  { family: 'ipv6', address: 'fc00::', prefix: 7, inside: 'fd00::1', name: 'unique local' },
  { family: 'ipv6', address: 'fe80::', prefix: 10, inside: 'fe80::1', name: 'link-local' },
  { family: 'ipv6', address: 'ff00::', prefix: 8, inside: 'ff02::1', name: 'multicast' },
];

const blocked = new BlockList();
for (const range of SPECIAL_PURPOSE) blocked.addSubnet(range.address, range.prefix, range.family);

/** IPv6 global unicast: the only IPv6 addresses a webhook may reach, less the rows above. */
const globalUnicast = new BlockList();
globalUnicast.addSubnet('2000::', 3, 'ipv6');

/** The eight groups of an IPv6 address in hex, or null if it is not one a URL can hold. */
function groupsOf(address: string): string[] | null {
  let canonical: string;
  try {
    // written in hex, compressed and lower case; a zone (fe80::1%en0) is refused here
    canonical = new URL(`http://[${address}]`).hostname.slice(1, -1);
  } catch {
    return null;
  }
  const [head, tail] = canonical.split('::');
  const left = head ? head.split(':') : [];
  const right = tail ? tail.split(':') : [];
  const zeros = tail === undefined ? [] : Array<string>(8 - left.length - right.length).fill('0');
  return [...left, ...zeros, ...right];
}

/**
 * The IPv4 address an IPv6 address carries in its last 32 bits, for the two
 * forms judged as that address: IPv4-mapped (::ffff:a.b.c.d, how a dual-stack
 * lookup gives an IPv4 address) and NAT64 (64:ff9b::a.b.c.d). Null for any
 * other address. IPv4-compatible (::a.b.c.d, deprecated) and IPv4-translated
 * (::ffff:0:a.b.c.d) forms are not among them: outside 2000::/3, they are
 * refused, whatever they hold.
 */
function embeddedIpv4(groups: string[]): string | null {
  const head = groups.slice(0, 6).join(':');
  if (!['0:0:0:0:0:ffff', '64:ff9b:0:0:0:0'].includes(head)) return null;
  const [high, low] = groups.slice(6).map((group) => Number.parseInt(group, 16));
  return `${high >> 8}.${high & 255}.${low >> 8}.${low & 255}`;
}

/** Whether `address` (an IP address) is one a webhook may not reach. */
export function isPrivateAddress(address: string): boolean {
  const family = isIP(address);
  if (family === 0) return true;
  if (family === 4) return blocked.check(address, 'ipv4');
  const groups = groupsOf(address);
  if (!groups) return true;
  // a form that holds an IPv4 address is judged as that address. (A BlockList already checks
  // IPv4 against IPv6 rules in mapped form, so ::ffff:0:0/96 must not be a rule: it would
  // refuse every IPv4 address.)
  const ipv4 = embeddedIpv4(groups);
  if (ipv4 !== null) return blocked.check(ipv4, 'ipv4');
  return !globalUnicast.check(address, 'ipv6') || blocked.check(address, 'ipv6');
}

/** Why a target was refused, in words for the owner and the delivery log. */
export class TargetRefused extends Error {
  override name = 'TargetRefused';
}

/**
 * The address to connect to for `url`, after the checks above. Throws
 * TargetRefused for a private address (unless allowed) or a name that does
 * not resolve.
 */
export async function resolveTarget(
  url: string,
  allowPrivate: boolean,
): Promise<{ address: string; family: 4 | 6 }> {
  const { hostname, username, password } = new URL(url);
  if (username || password)
    throw new TargetRefused('The address must not hold a user name or password.');
  const host = hostname.replace(/^\[|\]$/g, '');
  let found: Array<{ address: string; family: number }>;
  if (isIP(host)) found = [{ address: host, family: isIP(host) }];
  else {
    try {
      found = await lookup(host, { all: true, verbatim: true });
    } catch {
      throw new TargetRefused(`The name ${host} does not resolve.`);
    }
  }
  if (!found.length) throw new TargetRefused(`The name ${host} does not resolve.`);
  // every address the name has must be allowed, or a second lookup could pick another
  if (!allowPrivate && found.some((a) => isPrivateAddress(a.address)))
    throw new TargetRefused(
      'The address is private, loopback or link-local, which webhooks may not reach on this instance.',
    );
  const first = found[0];
  return { address: first.address, family: first.family === 6 ? 6 : 4 };
}
