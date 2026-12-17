/**
 * Writing a document costs its paragraphs and runs, never their square. The
 * XML library reindexes a parent's child list on every insertion or removal
 * that is not at the end, so a writer that edits the body (or a paragraph)
 * child by child does square work; these files, each accepted under the
 * default limits, would take minutes that way.
 *
 * Time is measured in the bar (benchmarks/engine), alone: the two writes at
 * the default paragraph limit take a sixth of the limit below alone, too close
 * to it with other test files on the machine, so here they keep what is
 * decided, at limits a tenth of the defaults, and their time is the bar case
 * named beside them.
 */
import { describe, expect, it } from 'vitest';
import { DEFAULT_LIMITS, type Limits } from '../../src/engine/common/limits';
import type { DocOrigin } from '../../src/engine/docx/merge';
import { parseDocx } from '../../src/engine/docx/parse';
import {
  applyParagraphEdits,
  writeMergedDocx,
  type ParagraphEdit,
} from '../../src/engine/docx/write';
import { documentParts } from './builders/packages';
import { buildZip } from './builders/zip';
import { cpuMsSince, cpuStart } from './builders/cpu-time';

/**
 * Fast enough to mean "not the square of the runs": rewriting the long
 * paragraph takes about 1.3 s alone (most of it reading and writing the
 * XML), and took minutes when the writers edited child by child.
 */
const QUICKLY_MS = 15_000;

const paragraph = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const SECTION = '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>';

function documentOf(paragraphs: string[]): Buffer {
  return buildZip(documentParts(paragraphs.join('') + SECTION));
}

async function timed<T>(run: () => Promise<T>): Promise<{ value: T; ms: number }> {
  const started = cpuStart();
  const value = await run();
  return { value, ms: cpuMsSince(started) };
}

/**
 * The default limits with a tenth of the paragraphs and of the document's
 * nodes, the two these bodies reach: in the same proportion, so a body at one
 * limit is within the other, as at the defaults.
 */
const TENTH: Limits = {
  ...DEFAULT_LIMITS,
  paragraphs: DEFAULT_LIMITS.paragraphs / 10,
  documentNodes: DEFAULT_LIMITS.documentNodes / 10,
};

/** As many paragraphs as the limit allows. */
const MANY = TENTH.paragraphs;
const numbered = (side: string): string[] =>
  Array.from({ length: MANY }, (_, i) => paragraph(`${side} ${i}`));

describe('writing a document at the paragraph limit', () => {
  // time: the bar's merge-documents (writes, reads back and checks such a body at the default limit)
  it('rebuilds a merged body', async () => {
    const main = documentOf(numbered('main'));
    const branch = documentOf(numbered('draft'));
    // Main's paragraphs, the draft's second one in place of Main's, and a typed resolution
    const origins: DocOrigin[] = Array.from({ length: MANY }, (_, index) => ({
      side: 'main',
      index,
    }));
    origins[1] = { side: 'branch', index: 1 };
    origins[2] = { side: 'main', index: 2, customText: 'typed' };
    const written = await writeMergedDocx(origins, { main, branch, base: main }, TENTH);
    const model = await parseDocx(written, { limits: TENTH });
    expect(model.blocks).toHaveLength(MANY);
    expect(model.blocks.slice(0, 4).map((block) => block.text)).toEqual([
      'main 0',
      'draft 1',
      'typed',
      'main 3',
    ]);
    expect(model.blocks.at(-1)?.text).toBe(`main ${MANY - 1}`);
  });

  // time: the bar's applyParagraphEdits-every-fifth (this input at the default limit)
  it('applies an edit every few paragraphs', async () => {
    const file = documentOf(numbered('p'));
    const edits: ParagraphEdit[] = [];
    for (let index = 0; index < MANY; index += 5) {
      if (index % 3 === 0) edits.push({ index, text: `changed ${index}` });
      else if (index % 3 === 1) edits.push({ index, text: `after ${index}`, op: 'insertAfter' });
      else edits.push({ index, text: '', op: 'delete' });
    }
    const written = await applyParagraphEdits(file, edits, { limits: TENTH });
    const texts = (await parseDocx(written, { limits: TENTH })).blocks.map((block) => block.text);
    // index 0 changed, 5 deleted, 10 kept with a paragraph after it, 15 changed
    expect(texts.slice(0, 13)).toEqual([
      'changed 0',
      'p 1',
      'p 2',
      'p 3',
      'p 4',
      'p 6',
      'p 7',
      'p 8',
      'p 9',
      'p 10',
      'after 10',
      'p 11',
      'p 12',
    ]);
    expect(texts).toContain('changed 15');
  });

  it('rewrites a paragraph of many runs in time proportional to its runs', async () => {
    // as many runs as the node limit allows: each is two elements and a run of text
    const runs = Math.floor(DEFAULT_LIMITS.documentNodes / 3) - 100;
    const long = `<w:p><w:pPr><w:jc w:val="center"/></w:pPr>${'<w:r><w:t>x</w:t></w:r>'.repeat(runs)}</w:p>`;
    const file = documentOf([paragraph('first'), long, paragraph('last')]);
    const edits: ParagraphEdit[] = [
      { index: 1, text: 'short now' },
      { index: 1, text: 'copied', op: 'insertAfter' },
    ];
    const { value: written, ms } = await timed(() => applyParagraphEdits(file, edits));
    expect(ms).toBeLessThan(QUICKLY_MS);
    const model = await parseDocx(written);
    // the copy is made after the paragraph was rewritten, as edits apply in order
    expect(model.blocks.map((block) => block.text)).toEqual([
      'first',
      'short now',
      'copied',
      'last',
    ]);
  });
});
