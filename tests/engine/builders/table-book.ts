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
  const wide = options.extraColumn !== undefined;
  const lastCol = wide ? 'C' : 'B';
  const total = rows.length + 2;
  const given = options.cells ?? {};
  const at = (address: string, value: string | number): string =>
    cell(address, given[address] ?? value);
  const sheetRows = [
    `<row r="1">${at('A1', 'Name')}${at('B1', amount)}${wide ? at('C1', options.extraColumn ?? '') : ''}${options.note ? at('E1', options.note) : ''}</row>`,
    ...rows.map(
      ([name, value], i) =>
        `<row r="${i + 2}">${at(`A${i + 2}`, name)}${at(`B${i + 2}`, value)}${wide ? at(`C${i + 2}`, 0) : ''}</row>`,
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
    ...(wide ? [`<tableColumn id="3" name="${options.extraColumn}"/>`] : []),
  ];
  parts.push(
    {
      name: 'xl/tables/table1.xml',
      content:
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        `<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Table1" displayName="Table1" ref="A1:${lastCol}${total}" totalsRowCount="1">` +
        `<autoFilter ref="A1:${lastCol}${total - 1}"/>${options.sorted ? `<sortState ref="A2:${lastCol}${total - 1}"><sortCondition ref="B2:B${total - 1}"/></sortState>` : ''}<tableColumns count="${columns.length}">${columns.join('')}</tableColumns>` +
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

/** Addresses in columns A to E, one column right. */
const shiftRight = (xml: string): string =>
  xml.replace(
    /\b([A-E])(\d+)\b/g,
    (_, column: string, row: string) => `${String.fromCodePoint(column.charCodeAt(0) + 1)}${row}`,
  );

/** The book with a column inserted at A: every cell and the table one column right. */
export async function withColumnInserted(book: Buffer): Promise<Buffer> {
  const zip = await JSZip.loadAsync(book);
  for (const name of ['xl/worksheets/sheet1.xml', 'xl/tables/table1.xml']) {
    const file = zip.file(name);
    if (!file) throw new Error(`no ${name}`);
    zip.file(name, shiftRight(await file.async('string')));
  }
  return zip.generateAsync({ type: 'nodebuffer' });
}
