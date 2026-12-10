/**
 * What the engine cannot compute is never shown as current (fourth review,
 * items 9 and 11). An array formula a change feeds is marked not
 * recalculated, and so is every cell it fills and every formula those feed,
 * which keep Excel's values rather than values computed from stale ones. A
 * change that feeds a formula only through a defined name is seen to feed it.
 */
import { describe, expect, it } from 'vitest';
import { cone, dependents } from '../../src/engine/xlsx/deps';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { upstream } from '../../src/engine/xlsx/trace';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { workbookParts, worksheet } from './builders/packages';
import { buildZip } from './builders/zip';

const book = (rows: string, names = ''): Buffer =>
  buildZip(
    workbookParts([''], names).map((entry) =>
      entry.name === 'xl/worksheets/sheet1.xml'
        ? { ...entry, content: worksheet(`<sheetData>${rows}</sheetData>`) }
        : entry,
    ),
  );

describe('an array formula a change feeds', () => {
  it.each([
    ['a Ctrl+Shift+Enter array', '<f t="array" ref="B1:B3">A1:A3*2</f>', ''],
    ['a dynamic array (SORT)', '<f t="array" ref="B1:B3">_xlfn._xlws.SORT(A1:A3)</f>', ''],
  ])('%s: its cells and what they feed are marked, keeping Excel’s values', async (_, f) => {
    const file = book(
      `<row r="1"><c r="A1"><v>1</v></c><c r="B1">${f}<v>2</v></c><c r="D1"><f>SUM(B1:B3)</f><v>12</v></c><c r="E1"><f>B2*1</f><v>4</v></c></row>` +
        '<row r="2"><c r="A2"><v>2</v></c><c r="B2"><v>4</v></c></row>' +
        '<row r="3"><c r="A3"><v>3</v></c><c r="B3"><v>6</v></c></row>',
    );
    const out = await applyEditsDetailed(file, [
      { kind: 'set', sheet: 'S1', addr: 'A2', input: '10' },
    ]);
    expect(out.notRecalculated?.toSorted()).toEqual(
      ["'S1'!B1", "'S1'!B2", "'S1'!B3", "'S1'!D1", "'S1'!E1"].toSorted(),
    );
    const cells = (await parseXlsx(out.buffer)).sheets[0].cells;
    expect([cells['1:4'].value, cells['1:5'].value]).toEqual([12, 4]);
  });
});

describe('a change feeding a formula through a defined name', () => {
  const names = '<definedNames><definedName name="Rate">S1!$A$1</definedName></definedNames>';
  const mk = (a1: number, a2: number): Buffer =>
    book(
      `<row r="1"><c r="A1"><v>${a1}</v></c><c r="B1"><f>Rate*A2</f><v>${a1 * a2}</v></c></row><row r="2"><c r="A2"><v>${a2}</v></c></row>`,
      names,
    );

  it('is in the change’s cone, as a direct reference is', async () => {
    const [base, main, branch] = await Promise.all(
      [mk(1, 1), mk(2, 1), mk(1, 3)].map((bytes) => parseXlsx(bytes)),
    );
    const merged = xlsxEngine.merge(base, main, branch, {});
    const deps = dependents(merged.model);
    expect([...cone(deps, merged.changedBy?.main ?? [])]).toEqual(['s1|1|2']);
    expect([...cone(deps, merged.changedBy?.branch ?? [])]).toEqual(['s1|1|2']);
  });

  it('is upstream of the output it feeds, so the output trace sees both sides feed it', async () => {
    const model = await parseXlsx(mk(1, 1));
    expect([...upstream(model, { sheet: 'S1', r: 1, c: 2 })].toSorted()).toEqual([
      's1|1|1',
      's1|1|2',
      's1|2|1',
    ]);
  });
});
