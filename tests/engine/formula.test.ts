import { describe, expect, it } from 'vitest';
import {
  AxisMap,
  canonicalFormula,
  relativeSignature,
  scanRefs,
  transformFormula,
} from '../../src/engine/xlsx/formula';

describe('formula reference scanner', () => {
  it('finds cells, ranges and sheet-qualified references, and skips functions, strings and numbers', () => {
    const f = `SUM(B2:B9)+'Rent Roll'!$C$4*Assumptions!D7+LOG10(A1)+"A1"+1.5E10+$A:$A`;
    const refs = scanRefs(f).map((t) => f.slice(t.start, t.end));
    expect(refs).toEqual(['B2:B9', "'Rent Roll'!$C$4", 'Assumptions!D7', 'A1', '$A:$A']);
  });

  it('rewrites references for an inserted row like Excel does', () => {
    // insert a row at 5: old rows >= 5 move down by one
    const map = [0, 1, 2, 3, 4, 6, 7, 8, 9, 10, 11];
    const tr = { newName: 'S', rows: new AxisMap(map, 1), cols: AxisMap.identity() };
    const lookup = (n: string) => (n.toLowerCase() === 's' ? tr : undefined);
    expect(transformFormula('SUM(B2:B9)', 'S', lookup)).toBe('SUM(B2:B10)'); // range expands
    expect(transformFormula('B4*$C$7', 'S', lookup)).toBe('B4*$C$8');
    expect(transformFormula('B4*S!C7', 'Other', lookup)).toBe('B4*S!C8');
  });

  it('turns references to deleted rows into #REF! and shrinks ranges', () => {
    const map = [0, 1, 2, 3, 0, 4, 5]; // row 4 deleted
    const tr = { newName: 'S', rows: new AxisMap(map, -1), cols: AxisMap.identity() };
    const lookup = () => tr;
    expect(transformFormula('B4+B5', 'S', lookup)).toBe('#REF!+B4');
    expect(transformFormula('SUM(B2:B6)', 'S', lookup)).toBe('SUM(B2:B5)');
  });

  it('gives a formula copied down a column the same relative signature, and canonicalises case and spacing', () => {
    expect(relativeSignature('B2*C2', 2, 4)).toBe(relativeSignature('B10*C10', 10, 4));
    expect(canonicalFormula('=sum( a1 , "x y")')).toBe('SUM(A1,"x y")');
  });
});
