/**
 * The document properties list each sheet and each name scoped to one
 * (TitlesOfParts: `Data`, `Data!Print_Titles`). A sheet the draft renamed is
 * renamed there too, its names with it, quoted as Excel writes them
 * (eleventh review, minor).
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { itemWorkbook } from './builders/items';

const CT = 'application/vnd.openxmlformats-officedocument';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const quoted = (name: string) => (/^\w+$/.test(name) ? name : `'${name}'`);

/** A workbook with sheets `name` and Out, a print title scoped to the first, and the properties Excel writes. */
async function book(name: string, a2: number): Promise<Buffer> {
  const bytes = itemWorkbook({
    sheets: [
      {
        name,
        rows: [
          ['Item', 'Amt'],
          ['a', a2],
        ],
      },
      { name: 'Out', rows: [['x']] },
    ],
    names: [
      { name: '_xlnm.Print_Titles', formula: `${quoted(name)}!$1:$1`, scope: 0 },
      { name: 'Rate', formula: `${quoted(name)}!$B$2` },
    ],
  });
  const zip = await JSZip.loadAsync(bytes);
  zip.file(
    'docProps/app.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>Microsoft Excel</Application><HeadingPairs><vt:vector size="4" baseType="variant"><vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant><vt:variant><vt:i4>2</vt:i4></vt:variant><vt:variant><vt:lpstr>Named Ranges</vt:lpstr></vt:variant><vt:variant><vt:i4>2</vt:i4></vt:variant></vt:vector></HeadingPairs><TitlesOfParts><vt:vector size="4" baseType="lpstr"><vt:lpstr>${name}</vt:lpstr><vt:lpstr>Out</vt:lpstr><vt:lpstr>${quoted(name)}!Print_Titles</vt:lpstr><vt:lpstr>Rate</vt:lpstr></vt:vector></TitlesOfParts></Properties>`,
  );
  const rels = (await zip.file('_rels/.rels')?.async('string')) ?? '';
  zip.file(
    '_rels/.rels',
    rels.replace(
      '</Relationships>',
      `<Relationship Id="rIdApp" Type="${REL}/extended-properties" Target="docProps/app.xml"/></Relationships>`,
    ),
  );
  const types = (await zip.file('[Content_Types].xml')?.async('string')) ?? '';
  zip.file(
    '[Content_Types].xml',
    types.replace(
      '</Types>',
      `<Override PartName="/docProps/app.xml" ContentType="${CT}.extended-properties+xml"/></Types>`,
    ),
  );
  return zip.generateAsync({ type: 'nodebuffer' });
}

async function titles(bytes: Buffer): Promise<string[]> {
  const xml =
    (await (await JSZip.loadAsync(bytes)).file('docProps/app.xml')?.async('string')) ?? '';
  const list = /<TitlesOfParts>([^]*?)<\/TitlesOfParts>/.exec(xml)?.[1] ?? '';
  return [...list.matchAll(/<vt:lpstr>([^<]*)<\/vt:lpstr>/g)].map((m) => m[1]);
}

describe('a sheet the draft renamed', () => {
  it('is renamed in the document properties, with the names scoped to it', async () => {
    const [base, main, draft] = await Promise.all([
      book('Data', 1),
      book('Data', 30),
      book('Q1 Data', 1),
    ]);
    const [b, m, d] = await Promise.all([base, main, draft].map(async (f) => xlsxEngine.parse(f)));
    const merged = xlsxEngine.merge(b, m, d, {});
    expect(merged.conflicts).toEqual([]);
    const written = await merged.write({ base, main, branch: draft });
    expect(written.writer).toBe('patch');
    expect(await titles(written.buffer)).toEqual([
      'Q1 Data',
      'Out',
      "'Q1 Data'!Print_Titles",
      'Rate',
    ]);
  });
});
