/**
 * References, default deny (guard B of the fifth review). When rows move,
 * anything in the package that refers to them in a place the shift does not
 * cover is named in a notice. Over every real workbook the scan finds no
 * such place, so a file with one fails here before it reaches a person.
 *
 * What it found: a colour scale's threshold given as a reference
 * (<cfvo type="formula" val="$T$5"/>, NewStyleConditionalFormattings.xlsx),
 * left pointing at the old row by a row insert. It is moved now.
 */
import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { DEFAULT_LIMITS } from '../../src/engine/common/limits';
import { openPackage } from '../../src/engine/xlsx/package';
import { unshiftedReferences } from '../../src/engine/xlsx/ref-scan';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { oneSheet } from './builders/packages';
import { buildZip, type RawEntry } from './builders/zip';
import { must } from '../helpers';
import { isKind } from '../../src/engine/common/file-kinds';

const DIR = join(__dirname, '../fixtures/real/xlsx');
const FILES = readdirSync(DIR).filter((name) => isKind(name, 'xlsx'));
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const ROWS =
  '<sheetData>' +
  [1, 2, 3, 4, 5, 6].map((r) => `<row r="${r}"><c r="A${r}"><v>${r}</v></c></row>`).join('') +
  '</sheetData>';

/** One sheet, S1, holding `after` after its cells, with `parts` the sheet's relationships reach. */
function book(after: string, parts: RawEntry[] = [], workbookParts: RawEntry[] = []): Buffer {
  const entries = oneSheet(ROWS + after);
  const sheetRels: RawEntry = {
    name: 'xl/worksheets/_rels/sheet1.xml.rels',
    content: `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="${RELS}">${parts
      .map(
        (part, i) =>
          `<Relationship Id="rX${i}" Type="${OFFICE}/other" Target="../${part.name.slice(3)}"/>`,
      )
      .join('')}</Relationships>`,
  };
  return buildZip([...entries, ...(parts.length ? [sheetRels] : []), ...parts, ...workbookParts]);
}

async function scan(file: Buffer, moved = ['S1']): Promise<string[]> {
  const pkg = await openPackage(file, DEFAULT_LIMITS);
  if (!pkg) throw new Error('not a workbook');
  return unshiftedReferences(pkg.verified, pkg.workbookPath, pkg.sheetPaths, moved);
}

describe('the reference scan', () => {
  it.each(FILES)(
    '%s: every reference to a sheet’s rows is in a place the shift moves',
    async (name) => {
      const pkg = await openPackage(readFileSync(join(DIR, name)), DEFAULT_LIMITS);
      if (!pkg) throw new Error('not a workbook');
      for (const sheet of pkg.sheetPaths.keys())
        expect(
          unshiftedReferences(pkg.verified, pkg.workbookPath, pkg.sheetPaths, [sheet]),
          sheet,
        ).toEqual([]);
    },
  );

  it('names a place nobody listed: on the sheet, in a part it owns, beside a sheet attribute', async () => {
    const file = book(
      '<webPublishItems count="1"><webPublishItem id="1" divId="d" sourceType="range" sourceRef="A5:B6" destinationFile="f.htm"/></webPublishItems>',
      [
        {
          name: 'xl/tables/tableSingleCells1.xml',
          content:
            '<singleXmlCells><singleXmlCell id="1" r="A5" connectionId="1"/></singleXmlCells>',
        },
        {
          name: 'xl/drawings/drawing1.xml',
          content: '<xdr:wsDr xmlns:xdr="x"><xdr:sp macro="" textlink="$A$5"/></xdr:wsDr>',
        },
      ],
      [
        {
          name: 'xl/other.xml',
          content: '<things><thing ref="A5" sheet="S1"/><thing ref="A5" sheet="Other"/></things>',
        },
      ],
    );
    expect((await scan(file)).toSorted()).toEqual([
      'xl/drawings/drawing1.xml <sp textlink>',
      'xl/other.xml <thing ref>',
      'xl/tables/tableSingleCells1.xml <singleXmlCell r>',
      'xl/worksheets/sheet1.xml <webPublishItem sourceRef>',
    ]);
    // a sheet whose rows did not move: nothing
    expect(await scan(file, ['S9'])).toEqual([]);
  });

  it('takes a name for a name, though it reads like a cell (a table named T1, a column named AB12)', async () => {
    const file = book('', [
      {
        name: 'xl/tables/table1.xml',
        content:
          '<table id="1" name="T1" displayName="T1" ref="A1:A6"><tableColumns count="1"><tableColumn id="1" name="AB12" uniqueName="AB12" dataCellStyle="C3"/></tableColumns><tableStyleInfo name="TableStyleMedium2"/></table>',
      },
    ]);
    expect(await scan(file)).toEqual([]);
  });

  it('finds qualified references anywhere, but not one into another workbook', async () => {
    const file = book(
      '',
      [],
      [{ name: 'xl/a.xml', content: '<a><b>\'S1\'!$A$5</b><c v="[1]S1!A5"/><d>S1!A:A</d></a>' }],
    );
    expect((await scan(file)).toSorted()).toEqual(['xl/a.xml <b>', 'xl/a.xml <d>']);
  });

  it('finds nothing in slicer and timeline caches, or in a pivot cache fed by the sheet from another', async () => {
    const file = book(
      '',
      [],
      [
        {
          name: 'xl/slicerCaches/slicerCache1.xml',
          content:
            '<slicerCacheDefinition name="Slicer_Region" sourceName="Region"><pivotTables><pivotTable tabId="2" name="PivotTable1"/></pivotTables><data><tabular pivotCacheId="1"><items count="1"><i x="0" s="1"/></items></tabular></data></slicerCacheDefinition>',
        },
        {
          name: 'xl/timelineCaches/timelineCache1.xml',
          content:
            '<timelineCacheDefinition name="NativeTimeline_Date" sourceName="Date"><pivotTables><pivotTable tabId="2" name="PivotTable1"/></pivotTables><state minimalRefreshVersion="6" lastRefreshVersion="6" pivotCacheId="1" filterType="unknown"><selection startDate="2020-01-01T00:00:00" endDate="2020-12-31T00:00:00"/><bounds startDate="2020-01-01T00:00:00" endDate="2021-01-01T00:00:00"/></state></timelineCacheDefinition>',
        },
        {
          name: 'xl/pivotCache/pivotCacheDefinition1.xml',
          content:
            '<pivotCacheDefinition><cacheSource type="worksheet"><worksheetSource ref="A1:A6" sheet="S1"/></cacheSource></pivotCacheDefinition>',
        },
      ],
    );
    expect(await scan(file)).toEqual([]);
  });
});

const sheetOf = async (buffer: Buffer) =>
  must((await JSZip.loadAsync(buffer)).file('xl/worksheets/sheet1.xml'), 'the sheet').async(
    'string',
  );

describe('a row insert', () => {
  it('moves a colour scale’s threshold given as a reference', async () => {
    const file = book(
      '<conditionalFormatting sqref="A1:A6"><cfRule type="colorScale" priority="1"><colorScale><cfvo type="formula" val="$A$5"/><cfvo type="max"/><color rgb="FFFF0000"/><color rgb="FF00FF00"/></colorScale></cfRule></conditionalFormatting>',
    );
    const out = await applyEditsDetailed(file, [{ kind: 'insertRow', sheet: 'S1', row: 1 }]);
    const xml = await sheetOf(out.buffer);
    expect(xml).toContain('<cfvo type="formula" val="$A$6"/>');
    expect(xml).toContain('<cfvo type="max"/>');
  });

  it('names what it cannot move: those places still point at the old rows', async () => {
    const file = book(
      '<webPublishItems count="1"><webPublishItem id="1" divId="d" sourceType="range" sourceRef="A5:B6" destinationFile="f.htm"/></webPublishItems>',
    );
    const out = await applyEditsDetailed(file, [{ kind: 'insertRow', sheet: 'S1', row: 1 }]);
    expect(out.notices.join(' ')).toContain(
      'still point at the old rows: xl/worksheets/sheet1.xml <webPublishItem sourceRef>',
    );
  });

  it('leaves a reference into another workbook as it is', async () => {
    const file = buildZip(
      oneSheet(
        '<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>[1]S1!A5+S1!A5</f><v>0</v></c></row></sheetData>',
      ),
    );
    const out = await applyEditsDetailed(file, [{ kind: 'insertRow', sheet: 'S1', row: 1 }]);
    expect(await sheetOf(out.buffer)).toContain("<f>[1]S1!A5+'S1'!A6</f>");
  });
});
