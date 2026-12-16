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
 * - A list's digest is the SHA-256, in lowercase hex, of its entries' hashes in
 *   order, joined by "\n".
 *
 * An entry shown clipped (its index in the page's `clipped`) cannot be checked
 * against its hash, as its whole text is not in the page; every other entry
 * can, and the digest checks that the hashes are the list's, all of them, in
 * order. Works the same in the browser and in Node (Web Crypto).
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

/** A list's digest, from its entries' hashes in order. */
export function listDigest(hashes: readonly string[]): Promise<string> {
  return sha256Hex(hashes.join('\n'));
}

/** What checking the pages of a list found. */
export interface ListCheck {
  /** every entry is there, in order, each one not clipped matches its hash, and the hashes the digest */
  ok: boolean;
  /** entries shown clipped, whose text could not be checked (their hashes still count) */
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
  const hashes: string[] = [];
  let unchecked = 0;
  let ok = true;
  for (const page of ordered) {
    if (page.from !== hashes.length || page.entries.length !== page.hashes.length) ok = false;
    for (const [i, entry] of page.entries.entries()) {
      if (page.clipped.includes(i)) unchecked++;
      else if ((await entryHash(entry)) !== page.hashes[i]) ok = false;
    }
    hashes.push(...page.hashes);
  }
  if (hashes.length !== count) ok = false;
  if ((await listDigest(hashes)) !== digest) ok = false;
  return { ok, unchecked };
}
