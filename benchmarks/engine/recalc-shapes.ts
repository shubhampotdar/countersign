/**
 * Six ordinary shapes of workbook whose formulas the engine recalculates
 * (the tenth review, should 1): each sized by one number, in three versions
 * for a merge (Main and the draft each change one input) and with one edit
 * (a typed number). The recalculation budget stops each at some size; the
 * tests find that size (tests/cli/recalc-shapes.test.ts), limitations.md
 * gives it, and the bar runs each at it (cases/recalc-shapes.ts).
 */
import { type Part, workbookParts, worksheet, zip } from './files';

export type Side = 'base' | 'main' | 'draft';

export interface RecalcShape {
  /** what the shape is, and what its size counts */
  what: string;
  /** the size counted: rows, sheets */
  unit: string;
  /** one version of the workbook at size `n` */
  build(side: Side, n: number): Buffer;
  /** the typed number of the edit case, into the base */
  edit: { sheet: string; addr: string; input: string };
  /** sizes the edge is looked for between */
  range: [number, number];
  /** where an edit (two evaluations) and a merge (four) stop recalculating, measured */
  edge: { edit: Edge; merge: Edge };
}

/**
 * The largest size recalculated, and what refuses the next: the formula
 * budget (the formulas are kept, marked), the cell limit (the file is
 * refused) or the merge's size limit (the merge is refused).
 */
export interface Edge {
  size: number;
  next: number;
  stoppedBy: 'budget' | 'cells' | 'merge size';
}

const edge = (
  edit: [number, Edge['stoppedBy']],
  merge: [number, Edge['stoppedBy']],
): { edit: Edge; merge: Edge } => ({
  edit: { size: edit[0], next: edit[0] + 1, stoppedBy: edit[1] },
  merge: { size: merge[0], next: merge[0] + 1, stoppedBy: merge[1] },
});

const escape = (text: string): string =>
  text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const text = (at: string, value: string): string =>
  `<c r="${at}" t="inlineStr"><is><t>${escape(value)}</t></is></c>`;
const number = (at: string, value: number): string => `<c r="${at}"><v>${value}</v></c>`;
const formula = (at: string, f: string, cached: number): string =>
  `<c r="${at}"><f>${escape(f)}</f><v>${cached}</v></c>`;

/** A1-style column letters, from 1. */
function letters(col: number): string {
  let out = '';
  for (let c = col; c > 0; c = Math.floor((c - 1) / 26))
    out = String.fromCharCode(65 + ((c - 1) % 26)) + out;
  return out;
}

/** A sheet of rows, each a list of cells. */
const sheet = (rows: string[][]): string =>
  worksheet(
    `<sheetData>${rows.map((cells, i) => `<row r="${i + 1}">${cells.join('')}</row>`).join('')}</sheetData>`,
  );

/** Main's and the draft's one change to a number: Main the `main`th, the draft the `draft`th. */
const changed = (side: Side, at: number, main: number, draft: number, value: number): number =>
  side === 'main' && at === main
    ? value + 1000
    : side === 'draft' && at === draft
      ? value + 2000
      : value;

/** Keys of the SUMIFS summary. */
const KEYS = 300;
/** Rows of the VLOOKUP shape's price list. */
const PRICES = 2_000;
/** Months of the INDEX/MATCH grid. */
const MONTHS = 12;
/** Rows of each sheet of the chain. */
const CHAIN_ROWS = 1_000;

export const RECALC_SHAPES: Record<string, RecalcShape> = {
  sumifs: {
    what: `a summary of ${KEYS} keys, each a SUMIFS over two whole columns of the data sheet; the size is the data's rows`,
    unit: 'data rows',
    edge: edge([51_772, 'budget'], [25_882, 'budget']),
    range: [1_000, 200_000],
    edit: { sheet: 'S1', addr: 'B10', input: '1000000' },
    build(side, n) {
      const data: string[][] = [];
      const totals = Array.from({ length: KEYS }, () => 0);
      for (let r = 1; r <= n; r++) {
        const value = changed(side, r, 10, 20, r);
        totals[r % KEYS] += value;
        data.push([text(`A${r}`, `k${r % KEYS}`), number(`B${r}`, value)]);
      }
      const summary = Array.from({ length: KEYS }, (_, i) => [
        text(`A${i + 1}`, `k${i}`),
        formula(`B${i + 1}`, `SUMIFS(S1!$B:$B,S1!$A:$A,A${i + 1})`, totals[i]),
      ]);
      return zip(workbookParts([sheet(data), sheet(summary)]));
    },
  },

  vlookup: {
    what: `a price list of ${PRICES.toLocaleString('en-US')} rows and a sheet of lookups into it, each a VLOOKUP over its two whole columns; the size is the lookups`,
    unit: 'lookups',
    edge: edge([20_808, 'budget'], [10_391, 'budget']),
    range: [1_000, 100_000],
    edit: { sheet: 'S1', addr: 'B5', input: '777' },
    build(side, n) {
      const price = (r: number): number => changed(side, r, 5, 6, r * 1.5);
      const list = Array.from({ length: PRICES }, (_, i) => [
        text(`A${i + 1}`, `p${i + 1}`),
        number(`B${i + 1}`, price(i + 1)),
      ]);
      const lookups = Array.from({ length: n }, (_, i) => {
        const k = ((i * 7) % PRICES) + 1;
        return [
          text(`A${i + 1}`, `p${k}`),
          formula(`B${i + 1}`, `VLOOKUP(A${i + 1},S1!$A:$B,2,FALSE)`, price(k)),
        ];
      });
      return zip(workbookParts([sheet(list), sheet(lookups)]));
    },
  },

  grid: {
    what: `a report of ${MONTHS} months by key, each cell an INDEX of the data by two MATCHes; the size is the keys (rows)`,
    unit: 'rows',
    edge: edge([926, 'budget'], [654, 'budget']),
    range: [100, 20_000],
    edit: { sheet: 'S1', addr: 'C11', input: '-1' },
    build(side, n) {
      const value = (r: number, m: number): number =>
        side === 'main' && r === 10 && m === 2
          ? -1
          : side === 'draft' && r === 20 && m === 3
            ? -2
            : r * 100 + m;
      const header = [
        text('A1', 'Key'),
        ...Array.from({ length: MONTHS }, (_, m) => text(`${letters(m + 2)}1`, `M${m + 1}`)),
      ];
      const data = [header];
      for (let r = 1; r <= n; r++)
        data.push([
          text(`A${r + 1}`, `a${r}`),
          ...Array.from({ length: MONTHS }, (_, m) =>
            number(`${letters(m + 2)}${r + 1}`, value(r, m + 1)),
          ),
        ]);
      const last = letters(MONTHS + 1);
      const report = [header];
      for (let i = 1; i <= n; i++) {
        const r = n + 1 - i;
        report.push([
          text(`A${i + 1}`, `a${r}`),
          ...Array.from({ length: MONTHS }, (_, m) =>
            formula(
              `${letters(m + 2)}${i + 1}`,
              `INDEX(S1!$B$2:$${last}$${n + 1},MATCH($A${i + 1},S1!$A$2:$A$${n + 1},0),MATCH(${letters(m + 2)}$1,S1!$B$1:$${last}$1,0))`,
              value(r, m + 1),
            ),
          ),
        ]);
      }
      return zip(workbookParts([sheet(data), sheet(report)]));
    },
  },

  running: {
    what: 'a column of amounts and beside it a running total, each SUM from the first row to its own; the size is the rows',
    unit: 'rows',
    edge: edge([117_677, 'budget'], [58_854, 'budget']),
    range: [1_000, 300_000],
    edit: { sheet: 'S1', addr: 'A5', input: '1000' },
    build(side, n) {
      const rows: string[][] = [];
      let total = 0;
      for (let r = 1; r <= n; r++) {
        const value = changed(side, r, 5, 6, r % 10);
        total += value;
        rows.push([number(`A${r}`, value), formula(`B${r}`, `SUM($A$1:A${r})`, total)]);
      }
      return zip(workbookParts([sheet(rows)]));
    },
  },

  chain: {
    what: `sheets of ${CHAIN_ROWS.toLocaleString('en-US')} rows, each row reading the same row of the sheet before it plus one, and a total on each; the size is the sheets`,
    unit: 'sheets',
    edge: edge([499, 'cells'], [146, 'merge size']),
    range: [2, 600],
    edit: { sheet: 'S1', addr: 'A5', input: '1000' },
    build(side, n) {
      const sheets: string[] = [];
      for (let s = 1; s <= n; s++) {
        const rows: string[][] = [];
        let total = 0;
        for (let r = 1; r <= CHAIN_ROWS; r++) {
          const first = changed(side, r, 5, 6, r);
          total += first + s - 1;
          rows.push([
            s === 1 ? number(`A${r}`, first) : formula(`A${r}`, `S${s - 1}!A${r}+1`, first + s - 1),
          ]);
        }
        rows[0].push(formula('B1', `SUM(A1:A${CHAIN_ROWS})`, total));
        sheets.push(sheet(rows));
      }
      return zip(workbookParts(sheets));
    },
  },

  table: {
    what: 'a table of items, quantities and prices with an amount column (quantity times price) and a totals row; the size is the rows',
    unit: 'rows',
    edge: edge([124_998, 'cells'], [56_453, 'merge size']),
    range: [1_000, 300_000],
    edit: { sheet: 'S1', addr: 'B6', input: '50' },
    build(side, n) {
      const qty = (r: number): number => changed(side, r, 5, 6, (r % 9) + 1);
      const rows: string[][] = [
        [text('A1', 'Item'), text('B1', 'Qty'), text('C1', 'Price'), text('D1', 'Amount')],
      ];
      let total = 0;
      for (let i = 1; i <= n; i++) {
        const r = i + 1;
        const amount = qty(i) * 2.5;
        total += amount;
        rows.push([
          text(`A${r}`, `item ${i}`),
          number(`B${r}`, qty(i)),
          number(`C${r}`, 2.5),
          formula(`D${r}`, `Table1[[#This Row],[Qty]]*Table1[[#This Row],[Price]]`, amount),
        ]);
      }
      const last = n + 2;
      rows.push([
        text(`A${last}`, 'Total'),
        formula(`D${last}`, 'SUBTOTAL(109,Table1[Amount])', total),
      ]);
      const parts: Part[] = workbookParts([
        sheet(rows).replace(
          '</worksheet>',
          '<tableParts count="1"><tablePart xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rT"/></tableParts></worksheet>',
        ),
      ]).map((part) =>
        part.name === '[Content_Types].xml'
          ? {
              ...part,
              content: String(part.content).replace(
                '</Types>',
                '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/></Types>',
              ),
            }
          : part,
      );
      parts.push(
        {
          name: 'xl/worksheets/_rels/sheet1.xml.rels',
          content:
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rT" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>',
        },
        {
          name: 'xl/tables/table1.xml',
          content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Table1" displayName="Table1" ref="A1:D${last}" totalsRowCount="1"><autoFilter ref="A1:D${last - 1}"/><tableColumns count="4"><tableColumn id="1" name="Item" totalsRowLabel="Total"/><tableColumn id="2" name="Qty"/><tableColumn id="3" name="Price"/><tableColumn id="4" name="Amount" totalsRowFunction="sum"><calculatedColumnFormula>Table1[[#This Row],[Qty]]*Table1[[#This Row],[Price]]</calculatedColumnFormula></tableColumn></tableColumns><tableStyleInfo name="TableStyleMedium2" showRowStripes="1"/></table>`,
        },
      );
      return zip(parts);
    },
  },
};
