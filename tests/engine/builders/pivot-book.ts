/**
 * A one-sheet workbook with a pivot table reading the sheet: records on
 * A1:C4 (Region, Item, Amt), a note in A6, and PivotTable1 placed at F1:G4,
 * its cache reading S1!A1:C4 with a field for each column. Options make the
 * book as Excel saves it after a column is inserted or deleted inside the
 * records, before the pivot table is refreshed: the source range moved and
 * the cache's fields as they were.
 */
import { oneSheet } from './packages';
import { buildZip, type RawEntry } from './zip';

export interface PivotBookOptions {
  /** the note in A6, outside the records and the pivot table */
  note?: string;
  /** a column "Note" inserted at B, inside the records */
  inserted?: boolean;
  /** column B (Item) deleted, inside the records */
  deleted?: boolean;
  /** a column inserted at G, inside the pivot table's output (which Excel itself refuses) */
  throughPivot?: boolean;
}

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const CT = 'application/vnd.openxmlformats-officedocument';

const letter = (c: number): string => String.fromCodePoint(64 + c);
const cell = (c: number, r: number, value: string | number): string =>
  typeof value === 'number'
    ? `<c r="${letter(c)}${r}"><v>${value}</v></c>`
    : `<c r="${letter(c)}${r}" t="inlineStr"><is><t>${value}</t></is></c>`;

export function pivotBook(options: PivotBookOptions = {}): Buffer {
  if (options.inserted && options.deleted) throw new Error('one column edit at a time');
  const records: Array<Array<string | number>> = [
    ['Region', 'Item', 'Amt'],
    ['North', 'Pens', 10],
    ['South', 'Ink', 20],
    ['North', 'Ink', 30],
  ];
  const columns = records.map((record) => {
    const row = [...record];
    if (options.inserted) row.splice(1, 0, record === records[0] ? 'Note' : 'n');
    if (options.deleted) row.splice(1, 1);
    return row;
  });
  const width = columns[0].length;
  // the pivot table's output, beside the records: two columns over, or three when a column was
  // inserted through it
  const left = width + 3;
  const outputWidth = options.throughPivot ? 3 : 2;
  const output: Array<Array<string | number>> = [
    ['Row Labels', 'Sum of Amt'],
    ['North', 40],
    ['South', 20],
    ['Grand Total', 60],
  ].map((row) => (options.throughPivot ? [row[0], '', row[1]] : row));
  const rows = columns.map((record, i) => {
    const r = i + 1;
    const own = record.map((value, j) => cell(j + 1, r, value)).join('');
    const pivot = output[i]
      .map((value, j) => (value === '' ? '' : cell(left + j, r, value)))
      .join('');
    return `<row r="${r}">${own}${pivot}</row>`;
  });
  rows.push(`<row r="6">${cell(1, 6, options.note ?? 'base')}</row>`);
  const source = `A1:${letter(width)}4`;
  const location = `${letter(left)}1:${letter(left + outputWidth - 1)}4`;
  const parts: RawEntry[] = oneSheet(`<sheetData>${rows.join('')}</sheetData>`).map((entry) => {
    if (entry.name === '[Content_Types].xml')
      return {
        ...entry,
        content: String(entry.content).replace(
          '</Types>',
          `<Override PartName="/xl/pivotTables/pivotTable1.xml" ContentType="${CT}.spreadsheetml.pivotTable+xml"/><Override PartName="/xl/pivotCache/pivotCacheDefinition1.xml" ContentType="${CT}.spreadsheetml.pivotCacheDefinition+xml"/></Types>`,
        ),
      };
    if (entry.name === 'xl/workbook.xml')
      return {
        ...entry,
        content: String(entry.content).replace(
          '</sheets>',
          '</sheets><pivotCaches><pivotCache cacheId="1" r:id="rIdPc"/></pivotCaches>',
        ),
      };
    if (entry.name === 'xl/_rels/workbook.xml.rels')
      return {
        ...entry,
        content: String(entry.content).replace(
          '</Relationships>',
          `<Relationship Id="rIdPc" Type="${R}/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition1.xml"/></Relationships>`,
        ),
      };
    return entry;
  });
  // the cache as last refreshed: a field for each of the three columns, whatever the source now covers
  const fields = ['Region', 'Item', 'Amt']
    .map((name) => `<cacheField name="${name}" numFmtId="0"><sharedItems/></cacheField>`)
    .join('');
  parts.push(
    {
      name: 'xl/worksheets/_rels/sheet1.xml.rels',
      content: `${XML}<Relationships xmlns="${PR}"><Relationship Id="rIdPt" Type="${R}/pivotTable" Target="../pivotTables/pivotTable1.xml"/></Relationships>`,
    },
    {
      name: 'xl/pivotTables/pivotTable1.xml',
      content: `${XML}<pivotTableDefinition xmlns="${MAIN}" name="PivotTable1" cacheId="1" dataCaption="Values" updatedVersion="6" minRefreshableVersion="3" createdVersion="6"><location ref="${location}" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/><pivotFields count="3"><pivotField axis="axisRow" showAll="0"/><pivotField showAll="0"/><pivotField dataField="1" showAll="0"/></pivotFields><rowFields count="1"><field x="0"/></rowFields><dataFields count="1"><dataField name="Sum of Amt" fld="2" baseField="0" baseItem="0"/></dataFields></pivotTableDefinition>`,
    },
    {
      name: 'xl/pivotTables/_rels/pivotTable1.xml.rels',
      content: `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition1.xml"/></Relationships>`,
    },
    {
      name: 'xl/pivotCache/pivotCacheDefinition1.xml',
      content: `${XML}<pivotCacheDefinition xmlns="${MAIN}" xmlns:r="${R}" saveData="0" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="0"><cacheSource type="worksheet"><worksheetSource ref="${source}" sheet="S1"/></cacheSource><cacheFields count="3">${fields}</cacheFields></pivotCacheDefinition>`,
    },
  );
  return buildZip(parts);
}
