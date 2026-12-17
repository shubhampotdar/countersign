/**
 * Diff summaries (counts and a line) are stored in the database by the two
 * files' hashes and DIFF_SUMMARY_VERSION, and outlive the process: a summary
 * stored by an older engine is shown until the version moves on. The version is
 * moved by hand, so this guards it: the summaries of a fixed set of comparisons
 * (every real file and every example) are hashed, and the hash is recorded next
 * to the version in diff-summary-version.json. When the engine's summaries
 * change and the version did not, this fails.
 *
 * After moving DIFF_SUMMARY_VERSION on, record the new hash:
 *   RECORD_DIFF_SUMMARIES=1 npx vitest run tests/server/diff-summary-version.test.ts
 */
import { createHash } from 'node:crypto';
import { readdirSync, readFileSync, writeFileSync } from 'node:fs';
import path from 'node:path';
import { afterAll, beforeAll, expect, it } from 'vitest';
import { kindFromName } from '../../src/server/file-kinds';
import { DIFF_SUMMARY_VERSION } from '../../src/server/workflow/comparisons';
import { openTestServices, PATIENT_TEST_MS, type TestServices } from './harness';

const RECORD = path.join(import.meta.dirname, 'diff-summary-version.json');
const REAL = path.resolve('tests/fixtures/real');
const EXAMPLES = path.resolve('examples');

let s: TestServices;
beforeAll(() => {
  s = openTestServices();
});
afterAll(() => s.close());

/** The files of a folder the engine reads, by kind, in a fixed order. */
function filesIn(dir: string): Map<string, string[]> {
  const byKind = new Map<string, string[]>();
  for (const name of readdirSync(dir).toSorted()) {
    const kind = kindFromName(name);
    if (kind) byKind.set(kind, [...(byKind.get(kind) ?? []), path.join(dir, name)]);
  }
  return byKind;
}

/**
 * The comparisons hashed: each real file against the next of its kind (so each
 * is read as an earlier and as a later version), and each example against every
 * other example of its kind (the versions of one model or one lease, and the
 * models against each other).
 */
function comparisons(): Array<[string, string]> {
  const pairs: Array<[string, string]> = [];
  for (const dir of ['xlsx', 'docx']) {
    const [files = []] = filesIn(path.join(REAL, dir)).values();
    for (let i = 0; i + 1 < files.length; i++) pairs.push([files[i], files[i + 1]]);
  }
  for (const files of filesIn(EXAMPLES).values())
    for (const a of files) for (const b of files) if (a !== b) pairs.push([a, b]);
  return pairs;
}

it(
  'records the hash of the diff summaries with the version that stores them',
  async () => {
    const hash = createHash('sha256');
    let compared = 0;
    for (const [a, b] of comparisons()) {
      const kind = kindFromName(a);
      if (!kind) throw new Error(`Not a file the engine reads: ${a}`);
      const [aBlob, bBlob] = await Promise.all([
        s.blobs.put(readFileSync(a)),
        s.blobs.put(readFileSync(b)),
      ]);
      // what is stored: the engine's counts and its line, nothing of the machine or the moment
      const { counts, summary } = await s.engine.run('diff', { kind, a: aBlob, b: bBlob });
      const names = [a, b].map((file) => path.relative(process.cwd(), file));
      hash.update(`${JSON.stringify([names, counts, summary])}\n`);
      compared++;
    }
    expect(compared).toBeGreaterThan(40);
    const now = { version: DIFF_SUMMARY_VERSION, hash: hash.digest('hex') };
    if (process.env.RECORD_DIFF_SUMMARIES)
      writeFileSync(RECORD, `${JSON.stringify(now, null, 2)}\n`);
    const recorded = JSON.parse(readFileSync(RECORD, 'utf8')) as typeof now;
    if (recorded.version === now.version)
      expect(
        now.hash,
        'diff summaries changed: bump DIFF_SUMMARY_VERSION and update the hash (RECORD_DIFF_SUMMARIES=1)',
      ).toBe(recorded.hash);
    else
      expect(
        recorded,
        `DIFF_SUMMARY_VERSION is ${now.version}, recorded with ${recorded.version}: update the hash (RECORD_DIFF_SUMMARIES=1)`,
      ).toEqual(now);
  },
  PATIENT_TEST_MS,
);
