/**
 * A frozen pane counts the columns and rows it freezes (xSplit, ySplit), its
 * first unfrozen cell (topLeftCell) right after them: a line the other side
 * inserted inside the frozen area freezes one more, as Excel does (the
 * twelfth review, minor 8). Not view state, which is left as it is.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { workbookParts, worksheet } from './builders/packages';
import { buildZip } from './builders/zip';

const text = (at: string, value: string) =>
  `<c r="${at}" t="inlineStr"><is><t>${value}</t></is></c>`;
const num = (at: string, value: number) => `<c r="${at}"><v>${value}</v></c>`;
const LETTERS = 'ABCDEFG';

/** Cells in column order. */
const sorted = (cells: string[]) =>
  cells.toSorted((x, y) =>
    (/r="([A-Z]+)/.exec(x)?.[1] ?? '').localeCompare(/r="([A-Z]+)/.exec(y)?.[1] ?? ''),
  );

/** Item, Q1..Q3 over rows 2..4; a column inserted at C ("New") or a row at 2 ("new row"); a pane. */
function book(options: { col?: boolean; row?: boolean; pane?: string } = {}): Buffer {
  const at = (c: number, r: number) =>
    `${LETTERS[options.col && c >= 2 ? c + 1 : c]}${options.row && r >= 2 ? r + 1 : r}`;
  const rows = new Map<number, string[]>();
  const put = (cell: string) => {
    const r = Number(/\d+/.exec(cell)?.[0]);
    rows.set(r, [...(rows.get(r) ?? []), cell]);
  };
  put(text(at(0, 1), 'Item'));
  for (let i = 1; i <= 3; i++) put(text(at(i, 1), `Q${i}`));
  for (let r = 2; r <= 4; r++) {
    put(text(at(0, r), `i${r}`));
    for (let i = 1; i <= 3; i++) put(num(at(i, r), r * i));
  }
  if (options.col)
    for (let r = 1; r <= 4; r++) put(num(`C${options.row && r >= 2 ? r + 1 : r}`, 100 + r));
  if (options.row) put(text('A2', 'new row'));
  const data = [...rows.keys()]
    .toSorted((x, y) => x - y)
    .map((r) => `<row r="${r}">${sorted(rows.get(r) ?? []).join('')}</row>`)
    .join('');
  const views = options.pane
    ? `<sheetViews><sheetView workbookViewId="0">${options.pane}</sheetView></sheetViews>`
    : '';
  return buildZip(workbookParts([worksheet(`${views}<sheetData>${data}</sheetData>`)]));
}

async function paneOf(base: Buffer, main: Buffer, draft: Buffer): Promise<string> {
  const models = await Promise.all([base, main, draft].map((file) => xlsxEngine.parse(file)));
  const result = xlsxEngine.merge(models[0], models[1], models[2], {});
  expect(result.conflicts).toEqual([]);
  const written = await result.write({ base, main, branch: draft });
  expect(written.writer).toBe('patch');
  const sheet =
    (await (
      await JSZip.loadAsync(written.buffer)
    )
      .file('xl/worksheets/sheet1.xml')
      ?.async('string')) ?? '';
  return /<pane\b[^>]*\/>/.exec(sheet)?.[0] ?? '';
}

const COLUMNS = '<pane xSplit="3" topLeftCell="D1" activePane="topRight" state="frozen"/>';
const ROWS = '<pane ySplit="3" topLeftCell="A4" activePane="bottomLeft" state="frozen"/>';

describe('a frozen pane and a line inserted inside what it freezes', () => {
  it('the draft freezes three columns, Main inserts one at C: four frozen', async () => {
    const pane = await paneOf(book(), book({ col: true }), book({ pane: COLUMNS }));
    expect(pane).toContain('xSplit="4"');
    expect(pane).toContain('topLeftCell="E1"');
  });

  it('the draft freezes three rows, Main inserts one at 2: four frozen', async () => {
    const pane = await paneOf(book(), book({ row: true }), book({ pane: ROWS }));
    expect(pane).toContain('ySplit="4"');
    expect(pane).toContain('topLeftCell="A5"');
  });

  it('both freeze three columns, the draft inserts one at C (Excel freezes four there): four', async () => {
    const four = COLUMNS.replace('xSplit="3"', 'xSplit="4"').replace('D1', 'E1');
    const pane = await paneOf(
      book({ pane: COLUMNS }),
      book({ pane: COLUMNS, row: true }),
      book({ col: true, pane: four }),
    );
    expect(pane).toContain('xSplit="4"');
    expect(pane).toContain('topLeftCell="E1"');
    expect(pane).not.toContain('ySplit');
  });

  it('a split pane that is not frozen is measured in twips and stays', async () => {
    const split = '<pane xSplit="2400" ySplit="1200" topLeftCell="C3" activePane="bottomRight"/>';
    const pane = await paneOf(book(), book({ col: true, row: true }), book({ pane: split }));
    expect(pane).toContain('xSplit="2400"');
    expect(pane).toContain('ySplit="1200"');
  });
});
