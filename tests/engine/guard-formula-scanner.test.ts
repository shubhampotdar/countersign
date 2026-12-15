/**
 * Guard N (review 7): the formula scanner against an independent reading.
 * Over generated formulas and every formula in the real workbooks, a row or
 * column inserted or deleted never alters text in a string, in brackets
 * (structured references) or in a quoted sheet name; and where HyperFormula
 * parses the formula, its own row insert and delete give the same formula.
 */
import { readdirSync, readFileSync } from 'node:fs';
import { HyperFormula } from 'hyperformula';
import { describe, expect, it } from 'vitest';
import { AxisMap, transformFormula, type SheetTransform } from '../../src/engine/xlsx/formula';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { isKind } from '../../src/engine/common/file-kinds';

/** The protected stretches of a formula, read without the engine's scanner: strings, brackets, quoted names. */
function protectedText(formula: string): string[] {
  const out: string[] = [];
  for (let i = 0; i < formula.length; i++) {
    const ch = formula[i];
    if (ch === '"' || ch === "'") {
      let j = i + 1;
      for (; j < formula.length; j++)
        if (formula[j] === ch) {
          if (formula[j + 1] === ch) j++;
          else break;
        }
      out.push(formula.slice(i, j + 1));
      i = j;
    } else if (ch === '[') {
      let depth = 0;
      let j = i;
      for (; j < formula.length; j++) {
        if (formula[j] === "'") j++;
        else if (formula[j] === '[') depth++;
        else if (formula[j] === ']' && --depth === 0) break;
      }
      out.push(formula.slice(i, j + 1));
      i = j;
    }
  }
  return out;
}

/** Whether each stretch is still there, in order. */
function keptInOrder(stretches: string[], after: string): boolean {
  let from = 0;
  for (const stretch of stretches) {
    const at = after.indexOf(stretch, from);
    if (at < 0) return false;
    from = at + stretch.length;
  }
  return true;
}

const SIZE = 2000;
/** Row (or column) 3 inserted, or deleted. */
const axis = (change: 'insert' | 'delete'): AxisMap => {
  const map = [0];
  for (let x = 1; x < SIZE; x++)
    map.push(change === 'insert' ? (x < 3 ? x : x + 1) : x < 3 ? x : x === 3 ? 0 : x - 1);
  return new AxisMap(map, change === 'insert' ? 1 : -1);
};
const transforms = (axisName: 'rows' | 'cols', change: 'insert' | 'delete') => {
  const moved: SheetTransform = {
    newName: 'S',
    rows: axisName === 'rows' ? axis(change) : AxisMap.identity(),
    cols: axisName === 'cols' ? axis(change) : AxisMap.identity(),
  };
  return (name: string) => (name.toLowerCase() === 's' ? moved : undefined);
};

/** Formulas built from the pieces that have fooled scanners: strings, structured refs, quoted names, names. */
function generated(): string[] {
  const refs = [
    'B2',
    'B4',
    '$C$7',
    'B2:B9',
    'A:A',
    '3:5',
    "'2024 Q1'!B3",
    'Other!$D4',
    "'It''s'!C3:C9",
    'S!A5',
  ];
  const noise = [
    '"A1"',
    '"B4 and S!C7"',
    '"say ""B4"""',
    'Table1[[#This Row],[B4]]',
    'Table1[B4]',
    "Table1[[Q1'[B4']]]",
    'Rate',
    'Rate2',
    'TAXRATE',
    'LOG10(B4)',
    '1.5E10',
    "'2024 Q1'!Rate",
  ];
  const out: string[] = [];
  let seed = 7;
  const next = (n: number): number => {
    seed = (seed * 1103515245 + 12345) % 2147483648;
    return seed % n;
  };
  for (let i = 0; i < 400; i++) {
    const parts = Array.from({ length: 2 + next(4) }, () =>
      next(2) ? refs[next(refs.length)] : noise[next(noise.length)],
    );
    out.push(i % 3 ? `SUM(${parts.join(',')})` : parts.join('&'));
  }
  return out;
}

async function realFormulas(): Promise<string[]> {
  const out = new Set<string>();
  const dir = 'tests/fixtures/real/xlsx';
  for (const name of readdirSync(dir).filter((file) => isKind(file, 'xlsx'))) {
    const model = await parseXlsx(readFileSync(`${dir}/${name}`)).catch(() => null);
    for (const sheet of model?.sheets ?? [])
      for (const cell of Object.values(sheet.cells)) if (cell.formula) out.add(cell.formula);
  }
  return [...out];
}

/** HyperFormula's text, made comparable: no spaces outside strings, upper case outside strings. */
const comparable = (formula: string): string =>
  formula
    .replace(/^=/, '')
    .split(/("(?:[^"]|"")*")/)
    .map((piece, i) => (i % 2 ? piece : piece.replace(/\s+/g, '').toUpperCase()))
    .join('');

describe('guard N: the formula scanner', () => {
  it('never alters a string, a bracket or a quoted name, over generated and real formulas', async () => {
    const formulas = [...generated(), ...(await realFormulas())];
    expect(formulas.length).toBeGreaterThan(700);
    const altered: string[] = [];
    for (const formula of formulas)
      for (const axisName of ['rows', 'cols'] as const)
        for (const change of ['insert', 'delete'] as const) {
          const after = transformFormula(formula, 'S', transforms(axisName, change));
          if (!keptInOrder(protectedText(formula), after))
            altered.push(`${axisName} ${change}: ${formula} -> ${after}`);
        }
    expect(altered).toEqual([]);
  });

  it('agrees with HyperFormula’s own row insert and delete where it parses the formula', () => {
    let compared = 0;
    const differ: string[] = [];
    for (const formula of generated()) {
      // HyperFormula has no structured references, and takes Rate2 for a cell (Excel's last column is XFD)
      if (formula.includes('[') || formula.includes('Rate2')) continue;
      for (const change of ['insert', 'delete'] as const) {
        const hf = HyperFormula.buildFromSheets(
          { S: [[`=${formula}`]], Other: [[]], '2024 Q1': [[]], "It's": [[]] },
          { licenseKey: 'gpl-v3' },
        );
        hf.addNamedExpression('Rate', '=1');
        hf.addNamedExpression('TAXRATE', '=1');
        const s = hf.getSheetId('S') ?? 0;
        if (hf.getCellValue({ sheet: s, row: 0, col: 0 }) instanceof Object) {
          const error = hf.getCellValue({ sheet: s, row: 0, col: 0 }) as { type?: string };
          if (
            error.type === 'ERROR' &&
            /parse/i.test(String((error as { message?: string }).message))
          )
            continue;
        }
        if (change === 'insert') hf.addRows(s, [2, 1]);
        else hf.removeRows(s, [2, 1]);
        const theirs = hf.getCellFormula({ sheet: s, row: 0, col: 0 });
        hf.destroy();
        if (!theirs) continue;
        const ours = transformFormula(formula, 'S', transforms('rows', change));
        // HyperFormula writes #REF! for a whole deleted reference in its own way: compare the rest
        if (ours.includes('#REF!') || theirs.includes('#REF!')) continue;
        compared++;
        if (comparable(ours) !== comparable(theirs))
          differ.push(`${change}: ${formula}: ours ${ours}, HyperFormula ${theirs}`);
      }
    }
    expect(compared).toBeGreaterThan(200);
    expect(differ).toEqual([]);
  });
});
