/**
 * Where a webhook may send (D19). Unless the operator allows it, a target
 * that is or resolves to a private, loopback, link-local or otherwise
 * non-public address is refused, so a workspace owner cannot use webhooks to
 * reach the server's own network. The address is resolved once and the
 * connection is made to that address, so a name cannot resolve to a public
 * address for the check and a private one for the request.
 */
import { lookup } from 'node:dns/promises';
import { BlockList, isIP } from 'node:net';

const blocked = new BlockList();
for (const [address, prefix] of [
  ['0.0.0.0', 8], // this network
  ['10.0.0.0', 8], // private
  ['100.64.0.0', 10], // carrier-grade NAT
  ['127.0.0.0', 8], // loopback
  ['169.254.0.0', 16], // link-local, cloud metadata
  ['172.16.0.0', 12], // private
  ['192.0.0.0', 24], // protocol assignments
  ['192.0.2.0', 24], // documentation
  ['192.168.0.0', 16], // private
  ['198.18.0.0', 15], // benchmarking
  ['198.51.100.0', 24], // documentation
  ['203.0.113.0', 24], // documentation
  ['224.0.0.0', 4], // multicast
  ['240.0.0.0', 4], // reserved, broadcast
] as const)
  blocked.addSubnet(address, prefix, 'ipv4');
for (const [address, prefix] of [
  ['::', 128], // unspecified
  ['::1', 128], // loopback
  ['64:ff9b::', 96], // NAT64
  ['100::', 64], // discard
  ['2001:db8::', 32], // documentation
  ['fc00::', 7], // unique local
  ['fe80::', 10], // link-local
  ['ff00::', 8], // multicast
] as const)
  blocked.addSubnet(address, prefix, 'ipv6');

/** Whether `address` (an IP address) is one a webhook may not reach. */
export function isPrivateAddress(address: string): boolean {
  const family = isIP(address);
  if (family === 0) return true;
  if (family === 4) return blocked.check(address, 'ipv4');
  // an IPv4-mapped address, however written, is judged as the IPv4 address it is. (A BlockList
  // already checks IPv4 against IPv6 rules in mapped form, so ::ffff:0:0/96 must not be a rule:
  // it would refuse every IPv4 address.)
  const canonical = new URL(`http://[${address}]`).hostname.slice(1, -1);
  const mapped = /^::ffff:([\da-f]{1,4}):([\da-f]{1,4})$/.exec(canonical);
  if (mapped) {
    const [high, low] = [mapped[1], mapped[2]].map((h) => Number.parseInt(h, 16));
    return blocked.check(`${high >> 8}.${high & 255}.${low >> 8}.${low & 255}`, 'ipv4');
  }
  return blocked.check(address, 'ipv6');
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
