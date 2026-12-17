/**
 * Shared formulas filled from their master by the engine's own reference
 * scan (parse.ts `sharedChild`, formula.ts `offsetFormula`). ExcelJS filled
 * them with a pattern that moved any cell-like text: on a GOV.UK model,
 * =IF(C$17="WD1",…) read as "WD2" and "WD3" down the column, so the diff
 * showed the wrong formula, recalculation computed it, and the rebuild wrote
 * it (the real-file run, 17 December). Only real references move.
 */
import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { isKind } from '../../src/engine/common/file-kinds';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { cellKey } from '../../src/engine/xlsx/types';
import { offsetFormula } from '../../src/engine/xlsx/formula';
import { oneSheet, workbookParts, worksheet } from './builders/packages';
import { buildZip } from './builders/zip';

const esc = (text: string) =>
  text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

/** Sheet S1: `master` in C1, shared down C1:C3, the children written as Excel writes them. */
function shared(master: string, extraSheet = false) {
  const sheet = worksheet(
    '<sheetData>' +
      `<row r="1"><c r="C1"><f t="shared" ref="C1:C3" si="0">${esc(master)}</f><v>0</v></c></row>` +
      '<row r="2"><c r="C2"><f t="shared" si="0"/><v>0</v></c></row>' +
      '<row r="3"><c r="C3"><f t="shared" si="0"/><v>0</v></c></row>' +
      '</sheetData>',
  );
  return buildZip(
    extraSheet
      ? workbookParts([sheet, worksheet('<sheetData/>')])
      : oneSheet(sheet.slice(sheet.indexOf('<sheetData'), sheet.lastIndexOf('</worksheet>'))),
  );
}

async function children(master: string) {
  const model = await parseXlsx(shared(master));
  const cells = model.sheets[0].cells;
  return [1, 2, 3].map((r) => cells[cellKey(r, 3)]?.formula);
}

describe('a shared formula’s children', () => {
  it('leave text in a string literal as it is', async () => {
    expect(await children('IF(C$17="WD1",A1,0)')).toEqual([
      'IF(C$17="WD1",A1,0)',
      'IF(C$17="WD1",A2,0)',
      'IF(C$17="WD1",A3,0)',
    ]);
  });

  it('leave a quoted sheet’s name as it is, and move the reference after it', async () => {
    expect(await children("'Q1 2024'!B1+'A1'!B1")).toEqual([
      "'Q1 2024'!B1+'A1'!B1",
      "'Q1 2024'!B2+'A1'!B2",
      "'Q1 2024'!B3+'A1'!B3",
    ]);
  });

  it('leave a structured reference’s column name, and text that reads like R1C1, as they are', async () => {
    expect(await children('SUM(Table1[C2])&"R1C1"&B1')).toEqual([
      'SUM(Table1[C2])&"R1C1"&B1',
      'SUM(Table1[C2])&"R1C1"&B2',
      'SUM(Table1[C2])&"R1C1"&B3',
    ]);
  });

  it('leave a defined name past the last column, and a function with digits, as they are', async () => {
    expect(await children('XFE1+LOG10(A1)')).toEqual([
      'XFE1+LOG10(A1)',
      'XFE1+LOG10(A2)',
      'XFE1+LOG10(A3)',
    ]);
  });
});

/** The real workbooks under tests/fixtures/real/xlsx. */
const REAL = join(__dirname, '../fixtures/real/xlsx');

describe('every real workbook', () => {
  it('reads each shared child as its master filled to it, wherever the file gives both', async () => {
    const wrong: string[] = [];
    let checked = 0;
    for (const name of readdirSync(REAL).filter((file) => isKind(file, 'xlsx'))) {
      const bytes = readFileSync(join(REAL, name));
      let model;
      try {
        model = await parseXlsx(bytes);
      } catch {
        continue; // a file the engine refuses has no formulas to check
      }
      const zip = await JSZip.loadAsync(bytes);
      for (const [i, sheet] of model.sheets.entries()) {
        const xml = await zip.file(`xl/worksheets/sheet${i + 1}.xml`)?.async('string');
        if (!xml) continue;
        // each group's master: its cell and its text, as the file writes it
        const masters = new Map<string, { r: number; c: number; text: string }>();
        for (const m of xml.matchAll(
          /<c r="([A-Z]+)(\d+)"[^>]*>\s*<f t="shared"[^>]*\bsi="(\d+)"[^>]*>([^<]+)<\/f>/g,
        )) {
          const [, letters, row, si, text] = m;
          const c = [...letters].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
          masters.set(si, {
            r: Number(row),
            c,
            text: text
              .replace(/&quot;/g, '"')
              .replace(/&amp;/g, '&')
              .replace(/&lt;/g, '<')
              .replace(/&gt;/g, '>')
              .replace(/&apos;/g, "'"),
          });
        }
        for (const m of xml.matchAll(
          /<c r="([A-Z]+)(\d+)"[^>]*>\s*<f t="shared"[^>]*\bsi="(\d+)"[^>]*\/>/g,
        )) {
          const [, letters, row, si] = m;
          const master = masters.get(si);
          if (!master) continue;
          const c = [...letters].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
          const got = sheet.cells[cellKey(Number(row), c)]?.formula;
          if (got === undefined) continue;
          checked++;
          const want = offsetFormula(master.text, Number(row) - master.r, c - master.c);
          if (got !== want)
            wrong.push(`${name} ${sheet.name}!${letters}${row}: ${got} (want ${want})`);
        }
      }
    }
    expect(checked).toBeGreaterThan(100);
    expect(wrong.slice(0, 10)).toEqual([]);
  }, 600_000);
});
