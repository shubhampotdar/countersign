import { describe, expect, it } from 'vitest';
import {
  compareOutput,
  mapOutputAnchors,
  outputImpact,
  outputKind,
  type OutputAnchor,
} from '../../src/engine/xlsx/outputs';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEdits } from '../../src/engine/xlsx/write';
import { makeXlsx } from '../helpers';

const SPEC = {
  Model: [
    ['Input', 'Value'],
    ['Rent', 100],
    ['Cap rate', 0.06],
    ['Value', '=B2/B3'],
    ['Return', '=B2/B4+0.1'],
    ['Multiple', '=B4/1000'],
  ],
};
const FMT = {
  'Model!B3': '0.00%',
  'Model!B4': '"$"#,##0',
  'Model!B5': '0.0%',
  'Model!B6': '0.00"x"',
};

describe('key outputs', () => {
  it('recognises percentages, multiples and currency from the number format', () => {
    expect(outputKind('0.0%')).toBe('percent');
    expect(outputKind('0.00"x"')).toBe('multiple');
    expect(outputKind('"$"#,##0_);("$"#,##0)')).toBe('currency');
    expect(outputKind('#,##0')).toBe('number');
  });

  it('reports the change in basis points for rates, in x for multiples and with % for amounts', async () => {
    const base = await makeXlsx(SPEC, FMT);
    const after = await applyEdits(base, [
      { kind: 'set', sheet: 'Model', addr: 'B3', input: '5.5%' },
    ]);
    const [baseModel, editedModel] = await Promise.all([parseXlsx(base), parseXlsx(after)]);
    const anchors: OutputAnchor[] = [
      { id: 1, label: 'Value', sheet: 'Model', r: 4, c: 2 },
      { id: 2, label: 'Return', sheet: 'Model', r: 5, c: 2 },
      { id: 3, label: 'Multiple', sheet: 'Model', r: 6, c: 2 },
      { id: 4, label: 'Cap rate', sheet: 'Model', r: 3, c: 2 },
    ];
    const imp = outputImpact(baseModel, anchors, baseModel, editedModel);
    // value 100/0.06 = 1,667 -> 100/0.055 = 1,818
    expect(imp[0]).toMatchObject({ kind: 'currency', changed: true });
    expect(imp[0].deltaText).toBe('+$152 (+9.1%)');
    // return = 0.06 + 0.1 -> 0.055 + 0.1: -50 bps
    expect(imp[1]).toMatchObject({ kind: 'percent', bps: -50, deltaText: '−50 bps' });
    expect(imp[2].deltaText).toBe('+0.15x');
    expect(imp[3]).toMatchObject({ bps: -50, before: { text: '6.00%' }, after: { text: '5.50%' } });
  });

  it('keeps following its cell when rows are inserted above it', async () => {
    const base = await makeXlsx(SPEC, FMT);
    const moved = await applyEdits(base, [
      { kind: 'insertRow', sheet: 'Model', row: 2 },
      { kind: 'set', sheet: 'Model', addr: 'A2', input: 'Note' },
    ]);
    const [baseModel, movedModel] = await Promise.all([parseXlsx(base), parseXlsx(moved)]);
    const anchor: OutputAnchor = { id: 1, label: 'Return', sheet: 'Model', r: 5, c: 2 };
    const [mapped] = mapOutputAnchors(baseModel, movedModel, [anchor]);
    expect(mapped).toMatchObject({ sheet: 'Model', r: 6, c: 2 });
    const [imp] = outputImpact(baseModel, [anchor], baseModel, movedModel);
    expect(imp).toMatchObject({ changed: false, deltaText: 'no change' });
    expect(imp.after?.addr).toBe('B6');
  });

  it('does not show a relative change when the value changes sign', () => {
    const anchor: OutputAnchor = { id: 1, label: 'NPV', sheet: 'S', r: 1, c: 1 };
    const r = compareOutput(
      anchor,
      {
        sheet: 'S',
        r: 1,
        c: 1,
        addr: 'A1',
        value: -100,
        text: '($100)',
        numFmt: '"$"#,##0_);("$"#,##0)',
      },
      {
        sheet: 'S',
        r: 1,
        c: 1,
        addr: 'A1',
        value: 250,
        text: '$250',
        numFmt: '"$"#,##0_);("$"#,##0)',
      },
    );
    expect(r.deltaText).toBe('+$350');
  });
});
