/**
 * The command line's diff of cells typed past the end of the data (the tenth
 * review, must 5): a row typed at row 7 of four and a note in C2 printed
 * "Rows inserted: 5–7" and "Columns inserted: C"; cells in F1 and G2
 * printed "Columns inserted: C–G". Lines holding something past the end are
 * added at the end; the empty ones before them are not lines.
 */
import { describe, expect, it } from 'vitest';
import { renderWorkbookDiff } from '../../src/cli/render';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { makeXlsx } from '../helpers';

type Row = Array<string | number | null>;

/** Four records in A1:B4, then rows set as given (1-based), as Excel stores them. */
function book(extra: Record<number, Row> = {}): Promise<Buffer> {
  const rows: Row[] = [1, 2, 3, 4].map((r) => [`r${r}`, r]);
  for (const [r, row] of Object.entries(extra)) {
    while (rows.length < Number(r)) rows.push([]);
    rows[Number(r) - 1] = row;
  }
  return makeXlsx({ Sheet1: rows });
}

async function printed(after: Promise<Buffer>): Promise<string> {
  const [a, b] = await Promise.all(
    [book(), after].map(async (file) => xlsxEngine.parse(await file)),
  );
  return renderWorkbookDiff(xlsxEngine.diff(a, b)).join('\n');
}

describe('cells typed past the end, on the command line', () => {
  it('a row typed at row 7 of four and a note in C2', async () => {
    const out = await printed(book({ 2: ['r2', 2, 'a note'], 7: ['r7', 7] }));
    expect(out).toContain('Workbook: 1 row added at the end, 1 column added at the end');
    expect(out).toContain('  Rows added at the end: 7');
    expect(out).toContain('  Columns added at the end: C');
    expect(out).not.toContain('inserted');
  });

  it('cells typed in F1 and G2', async () => {
    const out = await printed(
      book({ 1: ['r1', 1, null, null, null, 'x'], 2: ['r2', 2, null, null, null, null, 5] }),
    );
    expect(out).toContain('Workbook: 2 columns added at the end');
    expect(out).toContain('  Columns added at the end: F–G');
    expect(out).not.toContain('inserted');
  });
});
