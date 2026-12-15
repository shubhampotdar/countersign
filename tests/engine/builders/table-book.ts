/**
 * A one-sheet workbook holding an Excel table: Table1 on A1:B(n+1), a header
 * row (Name, Amt by default), n data rows and a totals row whose B cell is
 * SUBTOTAL(109,Table1[Amt]). Options change the table's definition the way
 * Excel writes it when a person widens, restyles or renames.
 */
import JSZip from 'jszip';
import { oneSheet } from './packages';
import { buildZip, type RawEntry } from './zip';

export interface TableBookOptions {
  /** the data rows, each [name, amount] */
  rows?: Array<[string, number]>;
  /** the second column's name (Excel renames it with its header cell) */
  amountName?: string;
  /** a third column, C, with this name: the table widened */
  extraColumn?: string;
  /** the table style */
  style?: string;
  /** cells to change: address to inline text or a number */
  cells?: Record<string, string | number>;
  /** a sort over every data row by the amount, as Excel stores one made from the filter button */
  sorted?: boolean;
  /** a cell E1 outside the table, for an edit elsewhere */
  note?: string;
  /** a third column, C, with this name, calculated: twice the amount, as Excel stores a calculated column */
  calculated?: string;
  /** the table's filter keeps the rows whose amount is 2 (a filterColumn on the amount, colId 1) */
  filtered?: boolean;
}

const text = (at: string, value: string): string =>
  `<c r="${at}" t="inlineStr"><is><t>${value}</t></is></c>`;
const number = (at: string, value: number): string => `<c r="${at}"><v>${value}</v></c>`;
const cell = (at: string, value: string | number): string =>
  typeof value === 'number' ? number(at, value) : text(at, value);

export function tableBook(options: TableBookOptions = {}): Buffer {
  const rows = options.rows ?? [
    ['a', 1],
    ['b', 2],
    ['c', 3],
  ];
  const amount = options.amountName ?? 'Amt';
  if (options.extraColumn !== undefined && options.calculated !== undefined)
    throw new Error('one third column: extraColumn or calculated');
  const wide = options.extraColumn !== undefined || options.calculated !== undefined;
  const twice = `Table1[[#This Row],[${amount}]]*2`;
  const third = (r: number, value: number): string =>
    options.calculated === undefined
      ? at(`C${r}`, 0)
      : `<c r="C${r}"><f>${twice}</f><v>${value * 2}</v></c>`;
  const lastCol = wide ? 'C' : 'B';
  const total = rows.length + 2;
  const given = options.cells ?? {};
  const at = (address: string, value: string | number): string =>
    cell(address, given[address] ?? value);
  const sheetRows = [
    `<row r="1">${at('A1', 'Name')}${at('B1', amount)}${wide ? at('C1', options.extraColumn ?? options.calculated ?? '') : ''}${options.note ? at('E1', options.note) : ''}</row>`,
    ...rows.map(
      ([name, value], i) =>
        `<row r="${i + 2}">${at(`A${i + 2}`, name)}${at(`B${i + 2}`, value)}${wide ? third(i + 2, value) : ''}</row>`,
    ),
    `<row r="${total}">${at(`A${total}`, 'Total')}<c r="B${total}"><f>SUBTOTAL(109,Table1[${amount}])</f><v>${rows.reduce((sum, [, value]) => sum + value, 0)}</v></c></row>`,
  ];
  const parts: RawEntry[] = oneSheet(
    `<sheetData>${sheetRows.join('')}</sheetData><tableParts count="1"><tablePart r:id="rT"/></tableParts>`,
  ).map((entry) =>
    entry.name === '[Content_Types].xml'
      ? {
          ...entry,
          content: String(entry.content).replace(
            '</Types>',
            '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/></Types>',
          ),
        }
      : entry,
  );
  const columns = [
    '<tableColumn id="1" name="Name" totalsRowLabel="Total"/>',
    `<tableColumn id="2" name="${amount}" totalsRowFunction="sum"/>`,
    ...(options.extraColumn === undefined
      ? []
      : [`<tableColumn id="3" name="${options.extraColumn}"/>`]),
    ...(options.calculated === undefined
      ? []
      : [
          `<tableColumn id="3" name="${options.calculated}"><calculatedColumnFormula>${twice}</calculatedColumnFormula></tableColumn>`,
        ]),
  ];
  parts.push(
    {
      name: 'xl/tables/table1.xml',
      content:
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        `<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Table1" displayName="Table1" ref="A1:${lastCol}${total}" totalsRowCount="1">` +
        `<autoFilter ref="A1:${lastCol}${total - 1}"${options.filtered ? '><filterColumn colId="1"><filters><filter val="2"/></filters></filterColumn></autoFilter>' : '/>'}${options.sorted ? `<sortState ref="A2:${lastCol}${total - 1}"><sortCondition ref="B2:B${total - 1}"/></sortState>` : ''}<tableColumns count="${columns.length}">${columns.join('')}</tableColumns>` +
        `<tableStyleInfo name="${options.style ?? 'TableStyleMedium2'}" showRowStripes="1"/></table>`,
    },
    {
      name: 'xl/worksheets/_rels/sheet1.xml.rels',
      content:
        '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rT" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>',
    },
  );
  return buildZip(parts);
}

/** Addresses in columns `from` to E, one column right. */
const shiftRight = (xml: string, from: string): string =>
  xml.replace(/\b([A-E])(\d+)\b/g, (whole, column: string, row: string) =>
    column < from ? whole : `${String.fromCodePoint(column.charCodeAt(0) + 1)}${row}`,
  );

/** A column a side inserts into the table, as Excel writes it. */
export interface InsertedColumn {
  /** its name, typed in its header cell (Note by default) */
  name?: string;
  /** its id in the table (99 by default) */
  id?: number;
  /** a calculated column: this formula in each data row and in the definition */
  formula?: string;
  /** no header cell written: the draft as an older builder made it */
  bare?: boolean;
}

/** The table's `tableColumn` elements, each whole. */
const TABLE_COLUMN = /<tableColumn [^>]*?\/>|<tableColumn [\s\S]*?<\/tableColumn>/g;

/**
 * The book with a column inserted at `at`: every cell from there one column
 * right. At A the table moves whole; at B or C, inside it, the table gains a
 * column there ("Note" unless named), its name typed in its header cell, as
 * Excel does.
 */
export async function withColumnInserted(
  book: Buffer,
  at: 'A' | 'B' | 'C' = 'A',
  column: InsertedColumn = {},
): Promise<Buffer> {
  const zip = await JSZip.loadAsync(book);
  const name = column.name ?? 'Note';
  const tableXml = await must(zip.file('xl/tables/table1.xml')).async('string');
  const ref = must(/ ref="A(\d+):([A-Z])(\d+)"/.exec(tableXml));
  const [top, bottom] = [Number(ref[1]), Number(ref[3])];
  const totals = / totalsRowCount="[1-9]/.test(tableXml) ? 1 : 0;
  const inside = at !== 'A';
  let sheetXml = shiftRight(await must(zip.file('xl/worksheets/sheet1.xml')).async('string'), at);
  if (inside) {
    // the header typed, and a calculated column's formula in each data row
    const cells = new Map<number, string>();
    if (!column.bare) cells.set(top, text(`${at}${top}`, name));
    if (column.formula)
      for (let r = top + 1; r <= bottom - totals; r++)
        cells.set(r, `<c r="${at}${r}"><f>${column.formula}</f></c>`);
    sheetXml = sheetXml.replace(
      /<row r="(\d+)"([^>]*)>([\s\S]*?)<\/row>/g,
      (whole, r: string, attrs: string, inner: string) => {
        const added = cells.get(Number(r));
        if (!added) return whole;
        const before = [...inner.matchAll(/<c r="([A-Z])\d+"[\s\S]*?(?:\/>|<\/c>)/g)];
        const after = before.find((one) => one[1] > at);
        const index = after?.index ?? inner.length;
        return `<row r="${r}"${attrs}>${inner.slice(0, index)}${added}${inner.slice(index)}</row>`;
      },
    );
  }
  zip.file('xl/worksheets/sheet1.xml', sheetXml);
  let shifted = shiftRight(tableXml, at);
  if (inside) {
    const index = at.charCodeAt(0) - 'A'.charCodeAt(0);
    // at the table's right edge the table and its filter reach the new column; the filter's
    // columns from there on are one further
    shifted = shifted
      .replace(
        /( ref="[A-Z]\d+:)([A-Z])(\d+")/g,
        (whole, start: string, end: string, row: string) =>
          end < at ? `${start}${at}${row}` : whole,
      )
      .replace(/<filterColumn colId="(\d+)"/g, (whole, id: string) =>
        Number(id) >= index ? `<filterColumn colId="${Number(id) + 1}"` : whole,
      );
    const definition = column.formula
      ? `<tableColumn id="${column.id ?? 99}" name="${name}"><calculatedColumnFormula>${column.formula}</calculatedColumnFormula></tableColumn>`
      : `<tableColumn id="${column.id ?? 99}" name="${name}"/>`;
    shifted = shifted.replace(
      /<tableColumns count="(\d+)">([\s\S]*?)<\/tableColumns>/,
      (_, count: string, inner: string) => {
        const columns = inner.match(TABLE_COLUMN) ?? [];
        columns.splice(index, 0, definition);
        return `<tableColumns count="${Number(count) + 1}">${columns.join('')}</tableColumns>`;
      },
    );
  }
  zip.file('xl/tables/table1.xml', shifted);
  return zip.generateAsync({ type: 'nodebuffer' });
}

/** Addresses in columns after `from` to E, one column left; those in `from` itself as #REF!. */
const shiftLeft = (xml: string, from: string): string =>
  xml.replace(/\b([A-E])(\d+)\b/g, (whole, column: string, row: string) =>
    column < from
      ? whole
      : column === from
        ? '#REF!'
        : `${String.fromCodePoint(column.charCodeAt(0) - 1)}${row}`,
  );

/**
 * The book with column `at` (inside the table) deleted, as Excel does it:
 * its cells gone, those right of it one column left, its table column gone,
 * and every structured reference to it in a formula #REF!.
 */
export async function withColumnDeleted(book: Buffer, at: 'B' | 'C'): Promise<Buffer> {
  const zip = await JSZip.loadAsync(book);
  let tableXml = await must(zip.file('xl/tables/table1.xml')).async('string');
  const index = at.charCodeAt(0) - 'A'.charCodeAt(0);
  let gone = '';
  tableXml = tableXml.replace(
    /<tableColumns count="(\d+)">([\s\S]*?)<\/tableColumns>/,
    (_, count: string, inner: string) => {
      const columns = inner.match(TABLE_COLUMN) ?? [];
      gone = must(/ name="([^"]*)"/.exec(columns[index] ?? ''))[1];
      columns.splice(index, 1);
      return `<tableColumns count="${Number(count) - 1}">${columns.join('')}</tableColumns>`;
    },
  );
  const broken = (xml: string): string =>
    xml.replace(new RegExp(`Table1\\[(?:\\[#This Row\\],)?\\[?${gone}\\]?\\]`, 'g'), '#REF!');
  // the table and its filter end a column sooner; the filter on the column goes, those after it
  // are one column nearer
  tableXml = tableXml
    .replace(/( ref="[A-Z]\d+:)([A-Z])(\d+")/g, (_, start: string, end: string, row: string) =>
      end >= at
        ? `${start}${String.fromCodePoint(end.charCodeAt(0) - 1)}${row}`
        : `${start}${end}${row}`,
    )
    .replace(/<filterColumn colId="(\d+)"[\s\S]*?<\/filterColumn>/g, (whole, id: string) =>
      Number(id) === index
        ? ''
        : Number(id) > index
          ? whole.replace(`colId="${id}"`, `colId="${Number(id) - 1}"`)
          : whole,
    )
    .replace(/<autoFilter ([^>]*)><\/autoFilter>/, '<autoFilter $1/>');
  zip.file('xl/tables/table1.xml', broken(tableXml));
  let sheetXml = await must(zip.file('xl/worksheets/sheet1.xml')).async('string');
  // the column's cells go, and its formulas' structured references to it break
  sheetXml = sheetXml.replace(
    new RegExp(`<c r="${at}\\d+"[^>]*?(?:\\/>|>[\\s\\S]*?<\\/c>)`, 'g'),
    '',
  );
  zip.file('xl/worksheets/sheet1.xml', broken(shiftLeft(sheetXml, at)));
  return zip.generateAsync({ type: 'nodebuffer' });
}

function must<T>(value: T | null | undefined): T {
  if (value === null || value === undefined) throw new Error('the table book has it');
  return value;
}
