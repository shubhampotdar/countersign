/**
 * Guard G of the sixth review, the sampled slice: when only one side
 * changed, the merge gives back that side. Each draft is a real file with
 * one mutation (builders/sweep.ts says how they are made and what is left
 * out); every seventh mutation of four files runs here, both ways round.
 * The whole sweep, every mutation of every real file, runs from
 * `npx tsx tests/engine/sweep-all.ts` (about eleven minutes).
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { mutations, sweepOne, type Kind } from './builders/sweep';

const SAMPLE: Array<[Kind, string]> = [
  ['xlsx', 'xlookup.xlsx'],
  ['xlsx', 'comments.xlsx'],
  ['docx', 'footnotes.docx'],
  ['docx', 'testComment.docx'],
];
const EVERY = 7;

describe.each(SAMPLE)('%s %s', (kind, name) => {
  const base = readFileSync(join(__dirname, '../fixtures/real', kind, name));

  it('gives back the draft, or names what it did not carry, for each mutation', async () => {
    const silent: string[] = [];
    const all = await mutations(base);
    for (const [i, mutation] of all.entries()) {
      if (i % EVERY) continue;
      for (const mirror of [false, true]) {
        const { outcome } = await sweepOne(kind, base, mutation, mirror);
        if (outcome === 'silent') silent.push(`${mirror ? 'Main' : 'draft'}: ${mutation.key}`);
      }
    }
    expect(silent).toEqual([]);
  }, 120_000);
});
