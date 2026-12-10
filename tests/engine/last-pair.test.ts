/**
 * Following a page of comments to a later version asks each engine's
 * `mapAnchor` the same question once per comment: the alignment of the two
 * versions is made once for the pair, not once per comment.
 */
import { describe, expect, it } from 'vitest';
import { lastPair } from '../../src/engine/common/last-pair';
import { normText } from '../../src/engine/docx/diff';
import { docxEngine } from '../../src/engine/docx/engine';
import type { DocBlock, DocModel } from '../../src/engine/docx/parse';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { cellKey, type SheetModel, type WorkbookModel } from '../../src/engine/xlsx/types';

describe('lastPair', () => {
  it('makes the value once while it is asked about the same pair', () => {
    let made = 0;
    const lengths = lastPair((a: string[], b: string[]) => {
      made++;
      return a.length + b.length;
    });
    const one = ['x'];
    const two = ['y', 'z'];
    for (let i = 0; i < 100; i++) expect(lengths(one, two)).toBe(3);
    expect(made).toBe(1);
  });

  it('makes it again for another pair, or the same models the other way round', () => {
    const calls: string[] = [];
    const joined = lastPair((a: { name: string }, b: { name: string }) => {
      calls.push(`${a.name}${b.name}`);
      return calls.length;
    });
    const a = { name: 'a' };
    const b = { name: 'b' };
    const c = { name: 'c' };
    joined(a, b);
    joined(a, c);
    joined(b, a);
    joined(b, a);
    joined(a, b);
    expect(calls).toEqual(['ab', 'ac', 'ba', 'ab']);
  });
});

/** A sheet of three columns of distinct text, its first row at `firstRow`. */
const sheet = (name: string, firstRow: number, rows: number): SheetModel => {
  const cells: SheetModel['cells'] = {};
  for (let i = 0; i < rows; i++)
    for (let c = 1; c <= 3; c++) {
      const r = firstRow + i;
      cells[cellKey(r, c)] = { r, c, value: `${name} line ${i} column ${c}` };
    }
  return { name, rowCount: firstRow + rows - 1, colCount: 3, cells };
};

const text = (i: number): string => `Paragraph ${i} of the agreement, in words of its own.`;
const block = (t: string, index: number): DocBlock => ({ index, kind: 'p', text: t, runs: [] });

describe('following comments to a later version', () => {
  it('follows every cell comment on a workbook whose rows moved down', () => {
    const rows = 2_000;
    const from: WorkbookModel = { sheets: [sheet('Plan', 1, rows)] };
    // two rows inserted at the top
    const to: WorkbookModel = { sheets: [sheet('Plan', 3, rows)] };
    for (let r = 1; r <= rows; r += 7)
      expect(xlsxEngine.mapAnchor(from, to, { sheet: 'Plan', r, c: 2, addr: `B${r}` })).toEqual({
        sheet: 'Plan',
        r: r + 2,
        c: 2,
        addr: `B${r + 2}`,
      });
    // a sheet the later version does not have
    expect(xlsxEngine.mapAnchor(from, to, { sheet: 'Gone', r: 1, c: 1 })).toBeNull();
  });

  it('follows every paragraph comment on a document with a paragraph inserted and one deleted', () => {
    const paragraphs = Array.from({ length: 2_000 }, (_, i) => text(i));
    const from: DocModel = { blocks: paragraphs.map(block) };
    const later = [...paragraphs];
    later.splice(1_500, 1);
    later.splice(10, 0, 'A paragraph added near the top.');
    const to: DocModel = { blocks: later.map(block) };
    for (let i = 0; i < paragraphs.length; i += 7) {
      const mapped = docxEngine.mapAnchor(from, to, { block: i, excerpt: text(i) });
      if (i === 1_500) expect(mapped).toBeNull();
      else
        expect(mapped).toEqual({
          block: i < 10 ? i : i < 1_500 ? i + 1 : i,
          excerpt: normText(text(i)),
        });
    }
  });
});
