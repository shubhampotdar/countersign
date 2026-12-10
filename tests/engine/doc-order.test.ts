/**
 * Order in a merged document (guard F of the fifth review): whatever each
 * side did and whatever is decided for each conflict, the paragraphs the
 * merged document takes from Main appear in Main's order, and those it takes
 * from the draft in the draft's; and the versions of the starting point's
 * paragraphs, whichever side's, in the starting point's order. That last law
 * is what catches the fault the review found: keeping a paragraph one side
 * deleted put it ahead of that side's rewrite of the paragraph before it
 * (a01, a02), which breaks neither side's own order, and the self-check did
 * not see it.
 */
import * as fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import { docxEngine } from '../../src/engine/docx/engine';
import type { Resolutions } from '../../src/engine/types';
import { documentParts } from './builders/packages';
import { buildZip } from './builders/zip';

const docx = (texts: string[]): Buffer =>
  buildZip(
    documentParts(
      texts.map((text) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`).join(''),
    ),
  );

/** What a side does to one paragraph of the starting point. */
type Op = 'keep' | 'edit' | 'rewrite' | 'delete';

/** Paragraph i of the starting point: four words of its own. */
const baseText = (i: number): string => `Para${i} alpha${i} beta${i} gamma${i}.`;

/** A side's version: each paragraph kept, edited (one word), rewritten (two words) or deleted, and new ones put in. */
function sideTexts(side: 'M' | 'D', ops: Op[], inserts: number[]): string[] {
  const out: string[] = [];
  ops.forEach((op, i) => {
    if (inserts.includes(i)) out.push(`New${side}${i} words of ${side}${i} here.`);
    if (op === 'keep') out.push(baseText(i));
    else if (op === 'edit') out.push(`Para${i} alpha${i} beta${i} gamma${i}${side}.`);
    else if (op === 'rewrite') out.push(`Para${i} alpha${i} other${side}${i} more${side}${i}.`);
  });
  if (inserts.includes(ops.length)) out.push(`New${side}end words of ${side} here.`);
  return out;
}

/** The positions of `texts` that come from `side`, in the order the merged document has them. */
function positionsIn(merged: string[], side: string[]): number[] {
  const at = new Map(side.map((text, i) => [text, i]));
  return merged.flatMap((text) => (at.has(text) ? [at.get(text) as number] : []));
}

/** For each merged paragraph that is a version of one of the starting point's, that one's place (its Para token). */
const baseOrigins = (merged: string[]): number[] =>
  merged.flatMap((text) => [...text.matchAll(/\bPara(\d+)\b/g)].map((match) => Number(match[1])));

/** In order, a paragraph kept in both sides' versions (a choice to keep both) twice in a row. */
const inOrder = (list: number[]): boolean => list.every((n, i) => i === 0 || list[i - 1] <= n);

const ascending = (list: number[]): boolean => list.every((n, i) => i === 0 || list[i - 1] < n);

const N = 6;
const side = fc.record({
  ops: fc.array(fc.constantFrom<Op>('keep', 'keep', 'edit', 'rewrite', 'delete'), {
    minLength: N,
    maxLength: N,
  }),
  inserts: fc.uniqueArray(fc.integer({ min: 0, max: N }), { maxLength: 2 }),
});

describe('a merged document', () => {
  it('keeps Main’s paragraphs in Main’s order and the draft’s in the draft’s, for every choice', async () => {
    const base = Array.from({ length: N }, (_, i) => baseText(i));
    const baseFile = docx(base);
    const baseModel = await docxEngine.parse(baseFile);
    await fc.assert(
      fc.asyncProperty(side, side, async (m, d) => {
        const mainTexts = sideTexts('M', m.ops, m.inserts);
        const draftTexts = sideTexts('D', d.ops, d.inserts);
        const [mainFile, draftFile] = [docx(mainTexts), docx(draftTexts)];
        const [main, draft] = await Promise.all(
          [mainFile, draftFile].map((file) => docxEngine.parse(file)),
        );
        const first = docxEngine.merge(baseModel, main, draft, {});
        // every conflict decided the same way: each choice in turn, by its place among the options
        const widest = Math.max(1, ...first.conflicts.map((conflict) => conflict.options.length));
        for (let choice = 0; choice < widest; choice++) {
          const resolutions: Resolutions = Object.fromEntries(
            first.conflicts.map((conflict) => [
              conflict.id,
              conflict.options[Math.min(choice, conflict.options.length - 1)].key,
            ]),
          );
          const result = docxEngine.merge(baseModel, main, draft, resolutions);
          const written = await result.write({ base: baseFile, main: mainFile, branch: draftFile });
          const merged = (await docxEngine.parse(written.buffer)).blocks.map((block) => block.text);
          expect(
            ascending(positionsIn(merged, mainTexts)),
            `Main's order in ${JSON.stringify(merged)}`,
          ).toBe(true);
          expect(
            ascending(positionsIn(merged, draftTexts)),
            `the draft's order in ${JSON.stringify(merged)}`,
          ).toBe(true);
          expect(
            inOrder(baseOrigins(merged)),
            `the starting point's order in ${JSON.stringify(merged)}`,
          ).toBe(true);
        }
      }),
      { numRuns: 150 },
    );
  }, 120_000);

  it('puts a kept paragraph after the other side’s rewrite of the one before it (a02)', async () => {
    const base = ['One.', 'Two alpha beta.', 'Three gamma delta.', 'Four.', 'Five.'];
    const main = ['One.', 'Two alpha beta.', 'Three gamma DELTA-main.', 'Four.', 'Five.'];
    const draft = ['One.', 'Two alpha beta EDIT.', 'Four.', 'Five.'];
    const files = { base: docx(base), main: docx(main), branch: docx(draft) };
    const [b, m, dr] = await Promise.all(
      [files.base, files.main, files.branch].map((file) => docxEngine.parse(file)),
    );
    const [conflict] = docxEngine.merge(b, m, dr, {}).conflicts;
    const result = docxEngine.merge(b, m, dr, { [conflict.id]: 'keep' });
    const written = await result.write(files);
    expect((await docxEngine.parse(written.buffer)).blocks.map((block) => block.text)).toEqual([
      'One.',
      'Two alpha beta EDIT.',
      'Three gamma DELTA-main.',
      'Four.',
      'Five.',
    ]);
  });
});
