/**
 * A manual page break between columns (<colBreaks><brk id="n">, after column
 * n) follows its column, as one between rows follows its row: a column
 * inserted before it moves it right, one deleted before it moves it left, and
 * a break after a deleted column goes with it.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { workbookParts, worksheet } from './builders/packages';
import { buildZip } from './builders/zip';

const LETTERS = 'ABCDEFG';
const text = (at: string, value: string) =>
  `<c r="${at}" t="inlineStr"><is><t>${value}</t></is></c>`;
const num = (at: string, value: number) => `<c r="${at}"><v>${value}</v></c>`;
const breaksAfter = (column: number) =>
  `<colBreaks count="1" manualBreakCount="1"><brk id="${column}" max="1048575" man="1"/></colBreaks>`;

/** Item, Q1..Q4 over rows 1..3; a column "New" inserted at C, or Q1 (B) deleted; the breaks after the cells. */
function book(options: { insert?: boolean; drop?: boolean; breaks?: string } = {}): Buffer {
  const names = ['Item', 'Q1', 'Q2', 'Q3', 'Q4'].filter((name) => !(options.drop && name === 'Q1'));
  if (options.insert) names.splice(2, 0, 'New');
  const rows = [1, 2, 3].map((r) => {
    const cells = names.map((name, i) => {
      const at = `${LETTERS[i]}${r}`;
      if (r === 1) return text(at, name);
      return i === 0 ? text(at, `i${r}`) : num(at, r * 10 + name.length + i);
    });
    return `<row r="${r}">${cells.join('')}</row>`;
  });
  return buildZip(
    workbookParts([worksheet(`<sheetData>${rows.join('')}</sheetData>${options.breaks ?? ''}`)]),
  );
}

async function breaksOf(base: Buffer, main: Buffer, draft: Buffer): Promise<string> {
  const models = await Promise.all([base, main, draft].map((file) => xlsxEngine.parse(file)));
  const result = xlsxEngine.merge(models[0], models[1], models[2], {});
  expect(result.conflicts).toEqual([]);
  const written = await result.write({ base, main, branch: draft });
  expect(written.lost ?? []).toEqual([]);
  expect(result.selfCheck(await xlsxEngine.parse(written.buffer)).ok).toBe(true);
  const sheet =
    (await (
      await JSZip.loadAsync(written.buffer)
    )
      .file('xl/worksheets/sheet1.xml')
      ?.async('string')) ?? '';
  return /<colBreaks\b[\s\S]*?<\/colBreaks>/.exec(sheet)?.[0] ?? '';
}

describe('a page break between columns and a column inserted or deleted', () => {
  it('Main has a break after D, the draft inserts a column at C: after E', async () => {
    const breaks = breaksAfter(4);
    const merged = await breaksOf(
      book({ breaks }),
      book({ breaks }),
      book({ insert: true, breaks: breaksAfter(5) }),
    );
    expect(merged).toContain('<brk id="5"');
  });

  it('the draft adds a break after D, Main inserts a column at C: after E', async () => {
    const merged = await breaksOf(book(), book({ insert: true }), book({ breaks: breaksAfter(4) }));
    expect(merged).toContain('<brk id="5"');
  });

  it('the draft adds a break after D, Main deletes B: after C', async () => {
    const merged = await breaksOf(book(), book({ drop: true }), book({ breaks: breaksAfter(4) }));
    expect(merged).toContain('<brk id="3"');
  });
});
