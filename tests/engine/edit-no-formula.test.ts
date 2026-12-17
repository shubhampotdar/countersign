/**
 * An edit to a workbook with no formula builds no calculation engine (Track
 * A, 17 December: a one-cell edit took 30–45 ms, most of it building the
 * engine and counting its work). Counted, not timed: the count of engines
 * built is what the change is about.
 */
import { describe, expect, it } from 'vitest';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { engineBuilds } from '../../src/engine/xlsx/recalc';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { makeXlsx } from '../helpers';

describe('an edit to a workbook with no formula', () => {
  it('builds no engine, over many edits, and writes each value', async () => {
    let bytes = await makeXlsx({ S: [[1]] });
    engineBuilds.count = 0;
    for (let i = 0; i < 20; i++) {
      const out = await applyEditsDetailed(bytes, [
        { kind: 'set', sheet: 'S', addr: 'A1', input: String(i) },
      ]);
      bytes = out.buffer;
    }
    expect(engineBuilds.count).toBe(0);
    const model = await parseXlsx(bytes);
    expect(model.sheets[0].cells['1:1']?.value).toBe(19);
  });

  it('a typed formula still builds one and is computed', async () => {
    const bytes = await makeXlsx({ S: [[2]] });
    engineBuilds.count = 0;
    const out = await applyEditsDetailed(bytes, [
      { kind: 'set', sheet: 'S', addr: 'B1', input: '=A1*3' },
    ]);
    expect(engineBuilds.count).toBeGreaterThan(0);
    const model = await parseXlsx(out.buffer);
    expect(model.sheets[0].cells['1:2']).toMatchObject({ formula: 'A1*3', value: 6 });
  });

  it('a workbook with a formula elsewhere still recalculates what the edit feeds', async () => {
    const bytes = await makeXlsx({ S: [[2, '=A1+1']] });
    const out = await applyEditsDetailed(bytes, [
      { kind: 'set', sheet: 'S', addr: 'A1', input: '5' },
    ]);
    const model = await parseXlsx(out.buffer);
    expect(model.sheets[0].cells['1:2']).toMatchObject({ value: 6 });
  });
});
