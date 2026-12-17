/**
 * A value typed in the cells a dynamic array fills (its spill range): Excel
 * shows #SPILL! in the formula's cell. A merge takes the typed value from the
 * side that typed it, whichever side that is, and marks the formula as not
 * recalculated, saying why, rather than writing its stale results as current
 * (the coordinator, after round 11: properties law 3 on xlookup.xlsx).
 * An edit refuses to type there, as Excel does.
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { diffWorkbooks } from '../../src/engine/xlsx/diff';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { mergeWorkbooks } from '../../src/engine/xlsx/merge';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { cellKey, type WorkbookModel } from '../../src/engine/xlsx/types';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { applyEdit, type Edit } from './builders/edits';
import { newProblems } from './builders/valid';

const file = readFileSync(join(__dirname, '../fixtures/real/xlsx/xlookup.xlsx'));
const SPILL_NOTICE =
  /typed in its way, so Excel shows #SPILL! there; it is not recalculated: Sheet1!C2 \(by D2\)/;

/**
 * xlookup.xlsx with a constant typed at D2, inside C2's spill range (C2:D2),
 * as Excel saves it: C2 holds #SPILL!; `ref` is the range its formula keeps.
 */
async function typedAtD2(ref = 'C2:D2'): Promise<Buffer> {
  const zip = await JSZip.loadAsync(file);
  const path = 'xl/worksheets/sheet1.xml';
  const xml = (await zip.file(path)?.async('string')) ?? '';
  const typed = xml.replace(
    '<c r="C2" t="str" cm="1"><f t="array" ref="C2:D2">_xlfn.XLOOKUP(B2,B5:B14,C5:D14)</f><v>Dianne Pugh</v></c><c r="D2" t="str"><v>Finance</v></c>',
    `<c r="C2" t="e" cm="1"><f t="array" ref="${ref}">_xlfn.XLOOKUP(B2,B5:B14,C5:D14)</f><v>#SPILL!</v></c><c r="D2"><v>0</v></c>`,
  );
  expect(typed).not.toBe(xml);
  zip.file(path, typed);
  return zip.generateAsync({ type: 'nodebuffer' });
}

/** xlookup.xlsx without its second sheet, through the engine's own edit. */
async function withoutSheet2(model: WorkbookModel): Promise<WorkbookModel> {
  return applyEdit(model, { kind: 'deleteSheet', sheet: 1 });
}

describe('a value typed in a dynamic array’s spill range', () => {
  it.each(['C2:D2', 'C2'])(
    'merges the same whichever side typed it (formula range %s): the typed value, the formula marked, the reason said',
    async (ref) => {
      const base = await parseXlsx(file);
      const typed = await parseXlsx(await typedAtD2(ref));
      const other = await withoutSheet2(base);
      for (const [main, draft] of [
        [typed, other],
        [other, typed],
      ]) {
        const merged = xlsxEngine.merge(base, main, draft, {});
        expect(merged.conflicts).toEqual([]);
        const sheet = merged.model.sheets[0];
        expect(sheet.cells[cellKey(2, 4)]?.value).toBe(0);
        expect(sheet.cells[cellKey(2, 3)]?.stale).toBe(true);
        expect(merged.notices).toEqual(
          expect.arrayContaining([expect.stringMatching(SPILL_NOTICE)]),
        );
      }
    },
  );

  it('is written as typed, the file valid, the formula’s cell named', async () => {
    const main = await typedAtD2();
    const [b, m, d] = await Promise.all([parseXlsx(file), parseXlsx(main), parseXlsx(file)]);
    const merged = xlsxEngine.merge(b, m, d, {});
    const written = await merged.write({ base: file, main, branch: file });
    expect(newProblems(written.buffer, [file, main], written.notices)).toEqual([]);
    const read = await parseXlsx(written.buffer);
    expect(read.sheets[0].cells[cellKey(2, 4)]?.value).toBe(0);
  });

  it('is refused as an edit, as Excel refuses to change part of an array', async () => {
    await expect(
      applyEditsDetailed(file, [{ kind: 'set', sheet: 'Sheet1', addr: 'D2', input: '0' }]),
    ).rejects.toThrow(/part of the array formula at C2:D2/);
  });

  it('takes an output a changed input recomputed as the array’s, not as typed', async () => {
    const base = await parseXlsx(file);
    // B2 is XLOOKUP's key: a new key changes C2 and D2 together, no #SPILL!
    const main = applyEdit(base, { kind: 'value', sheet: 0, r: 2, c: 2, value: 4390 });
    const draft = await withoutSheet2(base);
    const merged = xlsxEngine.merge(base, main, draft, {});
    expect((merged.notices ?? []).some((notice) => /#SPILL!/.test(notice))).toBe(false);
  });

  // every cell of the first sheet given a value, against every other side's edit: 117 cases, each
  // run once (it drew 200 at random from these, repeating some and missing others, and each cost
  // two merges with four recalculations each, which the comparison then left out, so it ran past
  // its time)
  it('keeps properties law 3 on xlookup.xlsx for every cell against every other side’s edit', async () => {
    const base = await parseXlsx(file);
    const places = Object.values(base.sheets[0].cells).map((cell) => ({ r: cell.r, c: cell.c }));
    const others: Edit[] = [
      { kind: 'deleteSheet', sheet: 1 },
      { kind: 'deleteSheet', sheet: 2 },
      { kind: 'value', sheet: 0, r: 2, c: 2, value: 4390 },
    ];
    const drafts = others.map((edit) => applyEdit(base, edit));
    let checked = 0;
    for (const [p, place] of places.entries())
      for (const [e, draft] of drafts.entries()) {
        // the value typed runs over -5..5 across the cases, as the drawn values did
        const value = ((p * others.length + e) % 11) - 5;
        const main = applyEdit(base, { kind: 'value', sheet: 0, r: place.r, c: place.c, value });
        // what recalculation gives is left out of the comparison, so it is not run
        const one = mergeWorkbooks(base, main, draft, {}, { recalc: false });
        const swapped = mergeWorkbooks(base, draft, main, {}, { recalc: false });
        if (one.conflicts.length || swapped.conflicts.length) continue;
        checked++;
        const changes = diffWorkbooks(one.model, swapped.model).sheets.flatMap((s) =>
          s.changes.filter((change) => change.type !== 'recalc'),
        );
        expect(changes, `${place.r},${place.c} = ${value} against edit ${e}`).toEqual([]);
      }
    expect(checked).toBeGreaterThan(places.length);
  });
});
