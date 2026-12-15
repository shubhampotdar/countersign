const paragraph = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

/**
 * Guard Q (review 7): how often the everyday operations are refused, over
 * every real file. Each is typed in a far empty cell (a number, a formula,
 * a label), a row inserted and deleted, two merges (each side typed in its
 * own cell; the draft inserted a row while Main typed), and a Word merge
 * (each side added a paragraph). The counts are asserted, so a change that
 * refuses more shows here; a label typed where nothing reads it marks
 * nothing; nothing everyday is refused.
 *
 * Over the 19 workbooks and 16 documents (10 December 2026) nothing is
 * refused, lost or failed. What is marked not recalculated:
 * - FormulaEvalTestData_Copy, every operation: its formulas with a computed
 *   reference (INDIRECT of a cell, OFFSET), which may read any cell.
 * - a row inserted, alone or in a merge: the formulas the engine does not
 *   compute (structured references in StructuredReferences and
 *   simple-monthly-budget; XLOOKUP in xlookup) that the moved rows feed.
 * Before review 7, a merge of two typed cells also marked the formulas
 * over tables (the merged model had none), and the label marked
 * INDIRECT("B9") and an ADDRESS with "[Book1]" in its text.
 */
import { readdirSync, readFileSync } from 'node:fs';
import { isKind, type KnownKind } from '../../src/engine/common/file-kinds';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { docxEngine } from '../../src/engine/docx/engine';
import type { CellEdit } from '../../src/engine/xlsx/edits';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { toA1 } from '../../src/engine/xlsx/a1';

type Outcome = 'written' | 'marked' | 'lost' | 'refused' | 'failed';

const XLSX = 'tests/fixtures/real/xlsx';
const DOCX = 'tests/fixtures/real/docx';
const files = (dir: string, kind: KnownKind): string[] =>
  readdirSync(dir)
    .filter((name) => isKind(name, kind))
    .toSorted();

/** What an operation came to: written as asked, written with marks, written losing something, refused, or failed. */
async function outcomeOf(
  run: () => Promise<{ notRecalculated?: string[]; lost?: string[] }>,
): Promise<[Outcome, string]> {
  try {
    const out = await run();
    if (out.lost?.length) return ['lost', out.lost.join(' ')];
    if (out.notRecalculated?.length) return ['marked', out.notRecalculated.slice(0, 3).join(' ')];
    return ['written', ''];
  } catch (error) {
    const name = (error as Error).constructor.name;
    const message = (error as Error).message.slice(0, 160);
    return [/Invalid|Unsafe|Refus/.test(name) ? 'refused' : 'failed', `${name}: ${message}`];
  }
}

async function xlsxRows(): Promise<Map<string, Record<string, [Outcome, string]>>> {
  const table = new Map<string, Record<string, [Outcome, string]>>();
  for (const name of files(XLSX, 'xlsx')) {
    const bytes = readFileSync(`${XLSX}/${name}`);
    const model = await parseXlsx(bytes).catch(() => null);
    const row: Record<string, [Outcome, string]> = {};
    table.set(name, row);
    if (!model) {
      row.read = ['refused', 'the file is not read'];
      continue;
    }
    const sheet = model.sheets[0];
    let lastRow = 1;
    let lastCol = 1;
    for (const cell of Object.values(sheet.cells)) {
      lastRow = Math.max(lastRow, cell.r);
      lastCol = Math.max(lastCol, cell.c);
    }
    const far = (dr: number, dc: number): string => toA1(lastRow + dr, lastCol + dc);
    const edit = (edits: CellEdit[]) => () => applyEditsDetailed(bytes, edits);
    const set = (addr: string, input: string): CellEdit => ({
      kind: 'set',
      sheet: sheet.name,
      addr,
      input,
    });
    row.number = await outcomeOf(edit([set(far(5, 2), '42')]));
    row.formula = await outcomeOf(edit([set(far(5, 2), '=1+1')]));
    row.label = await outcomeOf(edit([set(far(5, 2), 'note')]));
    row.insertRow = await outcomeOf(edit([{ kind: 'insertRow', sheet: sheet.name, row: 2 }]));
    row.deleteRow = await outcomeOf(
      edit([{ kind: 'deleteRow', sheet: sheet.name, row: lastRow + 1 }]),
    );
    const merge = (mainEdits: CellEdit[], draftEdits: CellEdit[]) => async () => {
      const main = (await applyEditsDetailed(bytes, mainEdits)).buffer;
      const draft = (await applyEditsDetailed(bytes, draftEdits)).buffer;
      const result = xlsxEngine.merge(model, await parseXlsx(main), await parseXlsx(draft), {});
      if (result.unresolved.length) throw new Error(`unresolved: ${result.unresolved.length}`);
      const out = await result.write({ base: bytes, main, branch: draft });
      if (!result.selfCheck(await parseXlsx(out.buffer)).ok) throw new Error('self-check');
      return out;
    };
    row.mergeCells = await outcomeOf(merge([set(far(5, 2), '42')], [set(far(7, 3), 'note')]));
    row.mergeRow = await outcomeOf(
      merge([set(far(5, 2), '42')], [{ kind: 'insertRow', sheet: sheet.name, row: 2 }]),
    );
  }
  return table;
}

async function docxRows(): Promise<Map<string, [Outcome, string]>> {
  const table = new Map<string, [Outcome, string]>();
  for (const name of files(DOCX, 'docx')) {
    const base = readFileSync(`${DOCX}/${name}`);
    const side = async (where: 'start' | 'end', text: string): Promise<Buffer> => {
      const zip = await JSZip.loadAsync(base);
      const xml = await (zip.file('word/document.xml')?.async('string') ?? '');
      zip.file(
        'word/document.xml',
        where === 'start'
          ? xml.replace(/(<w:body\b[^>]*>)/, `$1${paragraph(text)}`)
          : xml.replace(/(<w:sectPr\b(?:(?!<w:sectPr)[\s\S])*<\/w:body>)/, `${paragraph(text)}$1`),
      );
      return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
    };
    table.set(
      name,
      await outcomeOf(async () => {
        const main = await side('start', 'Main adds this.');
        const draft = await side('end', 'The draft adds this.');
        const [b, m, d] = await Promise.all(
          [base, main, draft].map((file) => docxEngine.parse(file)),
        );
        const result = docxEngine.merge(b, m, d, {});
        if (result.unresolved.length) throw new Error(`unresolved: ${result.unresolved.length}`);
        const out = await result.write({ base, main, branch: draft });
        if (!result.selfCheck(await docxEngine.parse(out.buffer)).ok) throw new Error('self-check');
        return out;
      }),
    );
  }
  return table;
}

describe('guard Q: refusal rate over the real files', () => {
  it('workbooks: the counts of each outcome', { timeout: 600_000 }, async () => {
    const table = await xlsxRows();
    const counts: Record<string, Record<Outcome, number>> = {};
    const lines: string[] = [];
    for (const [name, row] of table)
      for (const [operation, [outcome, why]] of Object.entries(row)) {
        counts[operation] ??= { written: 0, marked: 0, lost: 0, refused: 0, failed: 0 };
        counts[operation][outcome]++;
        if (outcome !== 'written') lines.push(`${operation} ${outcome} ${name}: ${why}`);
      }
    const marked = { written: 20, marked: 1, lost: 0, refused: 0, failed: 0 };
    const moved = { written: 17, marked: 4, lost: 0, refused: 0, failed: 0 };
    expect(counts, lines.join('\n')).toEqual({
      number: marked,
      formula: marked,
      label: marked,
      insertRow: moved,
      deleteRow: { written: 21, marked: 0, lost: 0, refused: 0, failed: 0 },
      mergeCells: marked,
      mergeRow: moved,
    });
    // what typing marks is only the formulas that may read any cell
    for (const operation of ['number', 'formula', 'label', 'mergeCells'])
      expect(table.get('FormulaEvalTestData_Copy.xlsx')?.[operation]?.[0]).toBe('marked');
  });

  it('documents: the counts of each outcome', { timeout: 600_000 }, async () => {
    const table = await docxRows();
    const counts: Record<Outcome, number> = {
      written: 0,
      marked: 0,
      lost: 0,
      refused: 0,
      failed: 0,
    };
    const lines: string[] = [];
    for (const [name, [outcome, why]] of table) {
      counts[outcome]++;
      if (outcome !== 'written') lines.push(`${outcome} ${name}: ${why}`);
    }
    expect(counts, lines.join('\n')).toEqual({
      written: 17,
      marked: 0,
      lost: 0,
      refused: 0,
      failed: 0,
    });
  });
});
