/**
 * What the engine does not model is merged three ways as a whole
 * (unmodelled.ts): a table's definition, a sheet's page setup or frozen
 * panes, any part or block outside the cells. Only the draft changed it: the
 * result has the draft's. Both changed it differently, or the draft's cannot
 * be carried: it is named, the write lists it as lost, and "Nothing is lost
 * in writing" fails on the merged file saying which side was kept. Before,
 * the patch writer kept Main's silently (the fifth review's t01).
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { xlsxChecks } from '../../src/engine/checks/xlsx-checks';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { oneSheet } from './builders/packages';
import { tableBook } from './builders/table-book';
import { buildZip } from './builders/zip';
import { must } from '../helpers';

const nothingLost = must(
  xlsxChecks.find((check) => check.key === 'xlsx.nothing-lost'),
  'the nothing-lost check',
);

async function merged(base: Buffer, main: Buffer, draft: Buffer) {
  const [b, m, d] = await Promise.all([base, main, draft].map((file) => xlsxEngine.parse(file)));
  const result = xlsxEngine.merge(b, m, d, {});
  expect(result.unresolved).toEqual([]);
  const written = await result.write({ base, main, branch: draft });
  const head = await xlsxEngine.parse(written.buffer);
  // the self-check sets the merge's verdict on the file it wrote, which the merge-time check reads
  const selfCheck = result.selfCheck(head);
  const check = nothingLost.run({ kind: 'xlsx', base: m, head, diff: xlsxEngine.diff(m, head) });
  return { written, head, check, selfCheck };
}

async function part(file: Buffer, name: string): Promise<string> {
  return (await (await JSZip.loadAsync(file)).file(name)?.async('string')) ?? '';
}

const table = (file: Buffer) => part(file, 'xl/tables/table1.xml');

describe('a table’s definition', () => {
  const base = tableBook({ note: 'n' });
  const mainEdit = tableBook({ note: 'n', cells: { E1: 'Main' } });

  it('widened in the draft only is widened in the result', async () => {
    const draft = tableBook({ note: 'n', extraColumn: 'Tax' });
    const out = await merged(base, mainEdit, draft);
    expect(await table(out.written.buffer)).toContain('ref="A1:C5"');
    expect(await table(out.written.buffer)).toContain('name="Tax"');
    expect(out.written.lost).toBeUndefined();
    expect(out.check.status).toBe('passed');
    expect(out.selfCheck.residue).toEqual([]);
  });

  it('restyled in the draft only is restyled in the result', async () => {
    const draft = tableBook({ note: 'n', style: 'TableStyleLight1' });
    const out = await merged(base, mainEdit, draft);
    expect(await table(out.written.buffer)).toContain('TableStyleLight1');
    expect(out.written.lost).toBeUndefined();
    expect(out.check.status).toBe('passed');
  });

  it('restyled on both sides differently is named, Main’s kept, and the check fails', async () => {
    const main = tableBook({ note: 'n', style: 'TableStyleDark1' });
    const draft = tableBook({ note: 'n', style: 'TableStyleLight1' });
    const out = await merged(base, main, draft);
    expect(await table(out.written.buffer)).toContain('TableStyleDark1');
    const named =
      'The draft’s change to the Excel table “Table1” (xl/tables/table1.xml), which Main also changed: Main’s is kept.';
    expect(out.written.lost).toEqual([named]);
    expect(out.written.notices.join(' ')).toContain(named);
    expect(out.head.unmerged).toEqual([named]);
    expect(out.check.status).toBe('failed');
    expect(out.check.findings.map((finding) => finding.message)).toContain(named);
  });

  it('restyled in the draft while Main inserted a row above it is restyled, and moved with the row', async () => {
    const main = (await applyEditsDetailed(base, [{ kind: 'insertRow', sheet: 'S1', row: 1 }]))
      .buffer;
    const draft = tableBook({ note: 'n', style: 'TableStyleLight1' });
    const out = await merged(base, main, draft);
    const xml = await table(out.written.buffer);
    expect(xml).toContain('ref="A2:B6"');
    expect(xml).toContain('TableStyleLight1');
    expect(out.written.lost).toBeUndefined();
    expect(out.check.status).toBe('passed');
  });
});

/** A one-sheet workbook whose sheet ends with `tail` after its cells. */
const sheetBook = (cells: string, tail = '', head = ''): Buffer =>
  buildZip(oneSheet(`${head}<sheetData>${cells}</sheetData>${tail}`));
const row1 = (a: number) =>
  `<row r="1"><c r="A1"><v>${a}</v></c></row><row r="2"><c r="A2"><v>2</v></c></row>`;
const MARGINS = (left: number) =>
  `<pageMargins left="${left}" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>`;
const FROZEN =
  '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>';
const VIEW = (cell: string) =>
  `<sheetViews><sheetView workbookViewId="0"><selection activeCell="${cell}" sqref="${cell}"/></sheetView></sheetViews>`;

describe('a sheet’s blocks outside its cells', () => {
  it('page margins changed in the draft only are the draft’s in the result', async () => {
    const base = sheetBook(row1(1), MARGINS(0.7));
    const out = await merged(
      base,
      sheetBook(row1(5), MARGINS(0.7)),
      sheetBook(row1(1), MARGINS(0.25)),
    );
    expect(await part(out.written.buffer, 'xl/worksheets/sheet1.xml')).toContain('left="0.25"');
    expect(out.written.lost).toBeUndefined();
  });

  it('frozen panes added in the draft are put in their place in the result', async () => {
    const base = sheetBook(row1(1), MARGINS(0.7));
    const out = await merged(
      base,
      sheetBook(row1(5), MARGINS(0.7)),
      sheetBook(row1(1), MARGINS(0.7), FROZEN),
    );
    const sheet = await part(out.written.buffer, 'xl/worksheets/sheet1.xml');
    expect(sheet).toMatch(/<sheetViews>.*state="frozen".*<\/sheetViews><sheetData>/);
    expect(out.written.lost).toBeUndefined();
  });

  it('page margins changed on both sides differently are named', async () => {
    const base = sheetBook(row1(1), MARGINS(0.7));
    const out = await merged(
      base,
      sheetBook(row1(1), MARGINS(0.5)),
      sheetBook(row1(1), MARGINS(0.25)),
    );
    expect(await part(out.written.buffer, 'xl/worksheets/sheet1.xml')).toContain('left="0.5"');
    expect(out.written.lost).toEqual([
      'The draft’s change to the page margins on “S1”, which Main also changed: Main’s is kept.',
    ]);
    expect(out.check.status).toBe('failed');
  });

  it('page breaks between columns added in the draft while Main inserted a row are carried: a row moves no column break', async () => {
    const base = sheetBook(row1(1), MARGINS(0.7));
    const main = (await applyEditsDetailed(base, [{ kind: 'insertRow', sheet: 'S1', row: 1 }]))
      .buffer;
    const BREAKS =
      '<colBreaks count="1" manualBreakCount="1"><brk id="2" max="1048575" man="1"/></colBreaks>';
    const out = await merged(base, main, sheetBook(row1(1), MARGINS(0.7) + BREAKS));
    expect(out.written.lost ?? []).toEqual([]);
    expect(await part(out.written.buffer, 'xl/worksheets/sheet1.xml')).toContain('<brk id="2"');
    expect(out.check.status).toBe('passed');
    expect(out.selfCheck.ok).toBe(true);
  });

  it('page margins changed in the draft while Main inserted a row are the draft’s: they hold no position', async () => {
    const base = sheetBook(row1(1), MARGINS(0.7));
    const main = (await applyEditsDetailed(base, [{ kind: 'insertRow', sheet: 'S1', row: 1 }]))
      .buffer;
    const out = await merged(base, main, sheetBook(row1(1), MARGINS(0.25)));
    expect(await part(out.written.buffer, 'xl/worksheets/sheet1.xml')).toContain('left="0.25"');
    expect(out.written.lost).toBeUndefined();
  });

  it('a different selected cell on each side is view state, not a change', async () => {
    const base = sheetBook(row1(1), '', VIEW('A1'));
    const out = await merged(
      base,
      sheetBook(row1(5), '', VIEW('B2')),
      sheetBook(row1(1), '', VIEW('C3')),
    );
    expect(out.written.lost).toBeUndefined();
    expect(out.check.status).toBe('passed');
  });
});
