/**
 * Moves in a two-way comparison of documents read as the merge reads them
 * (moves.ts identity, the twenty-fourth round): a block of any kind and length
 * by its wording, once each side; most of its words for a long one; a short
 * heading beside a block that moved with it. A wording repeated on both sides
 * that no neighbour tells apart is no move, and an edit is still one move.
 */
import { describe, expect, it } from 'vitest';
import { docxEngine } from '../../src/engine/docx/engine';
import type { DocDiff } from '../../src/engine/docx/diff';
import { documentParts } from './builders/packages';
import { buildZip } from './builders/zip';

const P = (text: string) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const H = (text: string) =>
  `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const T = (rows: string[][]) =>
  `<w:tbl>${rows.map((row) => `<w:tr>${row.map((cell) => `<w:tc>${P(cell)}</w:tc>`).join('')}</w:tr>`).join('')}</w:tbl>`;

const C = [
  '1. Definitions. In this Agreement the following terms have the meanings set out below.',
  '2. Term. This Agreement starts on the Effective Date and continues for three years.',
  '3. Fees. The Customer shall pay the fees in Schedule 2 within thirty days of invoice.',
  '4. Liability. Neither party limits its liability for death or personal injury caused by negligence.',
  '5. Termination. Either party may terminate this Agreement on ninety days written notice.',
  '6. Governing law. This Agreement is governed by the laws of England and Wales.',
  '7. Notices. Notices must be in writing and delivered by hand or by recorded post.',
  '8. Assignment. Neither party may assign this Agreement without the consent of the other.',
].map(P);

function moved(parts: readonly string[], from: number, to: number): string[] {
  const out = parts.filter((_, k) => k !== from);
  out.splice(to, 0, parts[from]);
  return out;
}

async function diff(before: readonly string[], after: readonly string[]): Promise<DocDiff> {
  const [a, b] = await Promise.all(
    [before, after].map((parts) => docxEngine.parse(buildZip(documentParts(parts.join(''))))),
  );
  return docxEngine.diff(a, b);
}

/** What the diff lists besides the paragraphs the same: status, and whether it is a move. */
function listed(found: DocDiff): string[] {
  return found.blocks
    .filter((block) => block.status !== 'same')
    .map(
      (block) =>
        `${block.status}${block.move ? (block.move.edited ? ' moved+edited' : ' moved') : ''}`,
    );
}

describe('moves in a two-way comparison of documents', () => {
  it('a paragraph moved', async () => {
    const found = await diff(C, moved(C, 3, 7));
    expect(listed(found)).toEqual(['deleted moved', 'inserted moved']);
    expect(found.counts).toMatchObject({ moved: 1, changes: 1, inserted: 0, deleted: 0 });
  });

  it('a paragraph moved and edited: one move, with its words', async () => {
    const after = moved(C, 3, 7).map((part) =>
      part.replace('by negligence', 'by gross negligence'),
    );
    const found = await diff(C, after);
    expect(listed(found)).toEqual(['deleted moved+edited', 'inserted moved+edited']);
    const to = found.blocks.find((block) => block.move?.from !== undefined);
    expect(to?.segments.filter((one) => one.op === 'ins').map((one) => one.text.trim())).toEqual([
      'gross',
    ]);
  });

  it('a short paragraph moved, under the eight words the comparison’s own rule takes', async () => {
    const line = P('Payment is due monthly.');
    const found = await diff([...C.slice(0, 2), line, ...C.slice(2)], [...C, line]);
    expect(listed(found)).toEqual(['deleted moved', 'inserted moved']);
    expect(found.counts.moved).toBe(1);
  });

  it('a run of three paragraphs moved', async () => {
    const found = await diff(C, [...C.slice(0, 2), ...C.slice(5), ...C.slice(2, 5)]);
    expect(found.counts).toMatchObject({ moved: 3, inserted: 0, deleted: 0 });
  });

  it('a heading moves with its clause', async () => {
    const found = await diff(
      [H('Fees'), C[2], H('Term'), C[1], H('Law'), C[5]],
      [H('Term'), C[1], H('Law'), C[5], H('Fees'), C[2]],
    );
    expect(found.counts).toMatchObject({ moved: 2, inserted: 0, deleted: 0 });
    expect(found.summary).not.toMatch(/added|removed/);
  });

  it('a table moved', async () => {
    const table = T([
      ['Item', 'Price'],
      ['Widget', '10'],
      ['Gadget', '20'],
    ]);
    const found = await diff([C[0], table, ...C.slice(1, 5)], [...C.slice(0, 5), table]);
    expect(listed(found)).toEqual(['deleted moved', 'inserted moved']);
  });

  it('two neighbours swapped: one move', async () => {
    const found = await diff(C, [C[0], C[2], C[1], ...C.slice(3)]);
    expect(found.counts).toMatchObject({ moved: 1, inserted: 0, deleted: 0 });
  });

  it('a paragraph moved and much reworded, most of its words kept: a move, as the merge reads it', async () => {
    const after = moved(C, 3, 7).map((part) =>
      part.replace(
        'Neither party limits its liability for death or personal injury caused by negligence',
        'Nothing limits either party liability for death or injury from its negligence or fraud',
      ),
    );
    const found = await diff(C, after);
    expect(listed(found)).toEqual(['deleted moved+edited', 'inserted moved+edited']);
  });

  it('a line repeated, deleted twice and inserted twice with no neighbour to tell: no move', async () => {
    const line = P('None.');
    const found = await diff(
      [line, ...C.slice(0, 4), line, ...C.slice(4)],
      [...C.slice(0, 2), line, ...C.slice(2, 6), line, ...C.slice(6)],
    );
    expect(found.counts.moved).toBe(0);
  });

  it('a paragraph rewritten where it stands is no move', async () => {
    const found = await diff(C, [
      ...C.slice(0, 3),
      P('4. Liability. Each party is liable in full.'),
      ...C.slice(4),
    ]);
    expect(found.counts.moved).toBe(0);
  });
});
