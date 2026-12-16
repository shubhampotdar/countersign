/**
 * What an evidence pack vouches for in the lists it cut. The pack shows the
 * first ENTRIES_SHOWN entries of a long list, and gives, signed with the rest of
 * the pack, how many it has (`cut`) and a digest of the whole list
 * (`cutDigests`). The rest is read a page at a time
 * (`GET /change-requests/:id/evidence/list`), each page with the hash of each
 * of its entries, so the pages loaded can be checked against the signed digest.
 *
 * - An entry's hash is the SHA-256, in lowercase hex, of its canonical JSON
 *   (RFC 8785, as the pack's signature uses) as stored: whole, never clipped.
 * - An entry's line is its hash; for an entry shown clipped, its hash, a space,
 *   and the hash of the entry as shown (clipped, with `clipped: true` where the
 *   list marks it).
 * - A list's digest is the SHA-256, in lowercase hex, of its entries' lines in
 *   order, joined by "\n".
 *
 * So every entry is checked as the page shows it: one not clipped against its
 * hash, one clipped (its index in the page's `clipped`) through its line, as
 * the digest vouches for what is shown of it as well as for the whole. The
 * whole text of a clipped entry is not in the page; its hash is, vouched for
 * the same way. Works the same in the browser and in Node (Web Crypto).
 */
import { canonicalJson } from '../../engine/browser';

/** A page of one list of an evidence pack, as `getEvidenceList` answers it. */
export interface EvidenceListPage {
  section: string;
  from: number;
  count: number;
  entries: unknown[];
  /** the hash of each entry, whole: as `entryHash` gives it */
  hashes: string[];
  /** the indexes, in this page, of entries shown clipped */
  clipped: number[];
}

async function sha256Hex(text: string): Promise<string> {
  const bytes = new TextEncoder().encode(text);
  const digest = await globalThis.crypto.subtle.digest('SHA-256', bytes);
  return [...new Uint8Array(digest)].map((b) => b.toString(16).padStart(2, '0')).join('');
}

/** An entry's hash: the SHA-256 of its canonical JSON. */
export function entryHash(entry: unknown): Promise<string> {
  return sha256Hex(canonicalJson(entry));
}

/** An entry's line: its hash, and, for an entry shown clipped, the hash of it as shown. */
export async function entryLine(hash: string, shown?: unknown): Promise<string> {
  return shown === undefined ? hash : `${hash} ${await entryHash(shown)}`;
}

/** A list's digest, from its entries' lines in order. */
export function listDigest(lines: readonly string[]): Promise<string> {
  return sha256Hex(lines.join('\n'));
}

/** What checking the pages of a list found. */
export interface ListCheck {
  /** every entry is there, in order, each one not clipped matches its hash, and the lines the digest */
  ok: boolean;
  /** entries shown clipped: checked as shown, but their whole text is not here to check */
  unchecked: number;
}

/**
 * Check the pages loaded of one list against the digest and count the signed pack gives for it
 * (`cutDigests[section]`, `cut[section]`). The pages must together be the whole list, from 0.
 */
export async function checkEvidenceList(
  pages: readonly EvidenceListPage[],
  digest: string,
  count: number,
): Promise<ListCheck> {
  const ordered = pages.toSorted((a, b) => a.from - b.from);
  const lines: string[] = [];
  let unchecked = 0;
  let ok = true;
  for (const page of ordered) {
    if (page.from !== lines.length || page.entries.length !== page.hashes.length) ok = false;
    const clipped = new Set(page.clipped);
    for (const [i, entry] of page.entries.entries()) {
      const hash = page.hashes[i] ?? '';
      if (clipped.has(i)) {
        unchecked++;
        lines.push(await entryLine(hash, entry));
      } else {
        if ((await entryHash(entry)) !== hash) ok = false;
        lines.push(hash);
      }
    }
  }
  if (lines.length !== count) ok = false;
  if ((await listDigest(lines)) !== digest) ok = false;
  return { ok, unchecked };
}
