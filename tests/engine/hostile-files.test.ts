/**
 * Hostile and oversized files, all generated here. Each must be refused with
 * the right error, quickly, before anything is expanded; nothing a refusal
 * names may come from the file. The ways round the first guard are in
 * `guard.test.ts`; the scan of XML is in `xml-scan.test.ts`.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { buildWordDocument } from '../../scripts/lib/word';
import { DEFAULT_LIMITS } from '../../src/engine/common/limits';
import { docxEngine } from '../../src/engine/docx/engine';
import { parseDocx } from '../../src/engine/docx/parse';
import { readStamp, stampPackage } from '../../src/engine/stamp';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { makeXlsx, must } from '../helpers';
import { expectInvalid, expectLimit, limits, MB, QUICKLY_MS } from './builders/refusals';
import { buildZip, endRecordOffset, type RawEntry } from './builders/zip';
import { cpuMsSince, cpuStart } from './builders/cpu-time';

/** A real two-sheet workbook. */
const workbook = (): Promise<Buffer> =>
  makeXlsx({ Inputs: [['Rate', 0.05]], Model: [['Value', '=Inputs!B1*100']] });

const document = (): Promise<Buffer> =>
  buildWordDocument(
    [
      ['h', '1. Term'],
      ['p', 'The term is five years.'],
    ],
    { creator: 'Tests', title: 'Lease' },
  );

/** Change parts of a package (new parts are added). */
async function withParts(
  file: Buffer,
  changes: Record<string, (xml: string) => string | Buffer>,
): Promise<Buffer> {
  const zip = await JSZip.loadAsync(file);
  for (const [path, change] of Object.entries(changes))
    zip.file(path, change((await zip.file(path)?.async('string')) ?? ''));
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

const zeros = (bytes: number): Buffer => Buffer.alloc(bytes);
const part = (name: string, content: string | Uint8Array = '<x/>'): RawEntry => ({ name, content });

describe('zip bombs', () => {
  it('refuses 50 MB of zeros in a part read as XML, within the size limits', async () => {
    const bomb = buildZip([part('xl/workbook.xml', zeros(50 * MB))]);
    expect(bomb.length).toBeLessThan(MB);
    await expectInvalid(() => parseXlsx(bomb), 'damaged');
  });

  it('stops inflating a part that holds more than it declares', async () => {
    const liar = buildZip([
      { name: 'xl/workbook.xml', content: zeros(20 * MB), declaredSize: 1024 },
    ]);
    const error = await expectInvalid(() => parseXlsx(liar), 'unsafe');
    expect(error.message).toMatch(/unpacks to more than it declares/);
  });

  it('refuses parts that overlap, the trick that lets one block be inflated thousands of times', async () => {
    const overlapping = buildZip([
      { name: 'a.xml', content: '<a/>', stored: true, coverFollowing: true },
      part('b.xml'),
      part('c.xml'),
    ]);
    const error = await expectInvalid(() => parseXlsx(overlapping), 'unsafe');
    expect(error.message).toMatch(/overlap/);
  });

  it('never opens an archive nested inside the file, so a recursive bomb or a quine stays inert', async () => {
    // a part that is itself a bomb: 4 GB declared inside a few bytes
    const inner = buildZip([{ name: 'r.zip', content: 'x', declaredSize: 0xfffffffe }]);
    const outer = await withParts(await workbook(), {
      'xl/embeddings/inner.zip': () => inner,
    });
    const started = cpuStart();
    const model = await parseXlsx(outer);
    expect(model.sheets.map((sheet) => sheet.name)).toEqual(['Inputs', 'Model']);
    expect(cpuMsSince(started)).toBeLessThan(QUICKLY_MS);
  });

  it('refuses a file of more parts than the limit before reading its directory', async () => {
    const many = buildZip(
      Array.from({ length: DEFAULT_LIMITS.zipEntries + 1 }, (_, i) => part(`p/${i}.xml`)),
    );
    await expectLimit(() => parseXlsx(many), 'zipEntries');
  });

  it('refuses a part over the part limit, and a file over the total, from what they declare', async () => {
    const big = buildZip([part('xl/workbook.xml', zeros(3 * MB))]);
    await expectLimit(() => parseXlsx(big, limits({ partBytes: 2 * MB })), 'partBytes');
    const several = buildZip([part('a.xml', zeros(2 * MB)), part('b.xml', zeros(2 * MB))]);
    const error = await expectLimit(
      () => parseXlsx(several, limits({ uncompressedBytes: 3 * MB })),
      'uncompressedBytes',
    );
    expect(error.message).toMatch(/^The file unpacks to 4 MB, more than the limit of 3 MB\. /);
  });
});

describe('names that leave the archive or repeat', () => {
  const unsafeNames = [
    '../evil.xml',
    'xl/../../evil.xml',
    '/etc/evil.xml',
    'C:/evil.xml',
    'xl\\..\\evil.xml',
    'evil\u0001.xml',
  ];
  it.each(unsafeNames)('refuses a part named %j, without quoting it', async (name) => {
    const error = await expectInvalid(() => parseXlsx(buildZip([part(name)])), 'unsafe');
    expect(error.message).toMatch(/^The file contains a part with an unsafe name/);
  });

  it('refuses two parts whose names differ only in case', async () => {
    const twins = buildZip([part('xl/workbook.xml'), part('XL/Workbook.xml')]);
    await expectInvalid(() => parseXlsx(twins), 'unsafe');
  });

  // the sixteenth review, should 4: a percent-escaped twin, which one reader opens and another not
  it.each([
    ['word/document.xml', 'w%6Frd/document.xml'],
    ['xl/workbook.xml', 'xl/w%6Frkbook.xml'],
    ['xl/workbook.xml', 'XL/W%4Frkbook.xml'],
  ])(
    'refuses %j beside %j, the same part once its escapes are read, in plain words',
    async (one, two) => {
      const twins = buildZip([part(one), part(two)]);
      const error = await expectInvalid(() => parseXlsx(twins), 'unsafe');
      expect(error.message).toBe(
        'The file contains two parts whose names are the same once escaped characters (such as “%6F” for “o”) are read, so programs could read different ones.',
      );
    },
  );

  it('takes an escaped name that is no other part’s', async () => {
    const one = buildZip([part('xl/workbook.xml'), part('xl/w%6Frkbook2.xml')]);
    const error = await parseXlsx(one).catch((caught: unknown) => caught);
    expect(String(error)).not.toMatch(/same once escaped/);
  });

  it('refuses a part whose local header names another part than its directory', async () => {
    const forked = buildZip([{ ...part('xl/workbook.xml'), localName: 'xl/other.xml' }]);
    await expectInvalid(() => parseXlsx(forked), 'unsafe');
  });

  it('refuses a part with a second, different Unicode name', async () => {
    const name = Buffer.from('../evil.xml', 'utf8');
    const field = Buffer.alloc(9 + name.length);
    field.writeUInt16LE(0x7075, 0);
    field.writeUInt16LE(5 + name.length, 2);
    name.copy(field, 9);
    const twoNames = buildZip([{ ...part('xl/workbook.xml'), extra: field }]);
    await expectInvalid(() => parseXlsx(twoNames), 'unsafe');
  });
});

describe('document type declarations', () => {
  const billionLaughs =
    '<?xml version="1.0"?><!DOCTYPE lolz [<!ENTITY lol "lol"><!ENTITY lol2 "&lol;&lol;&lol;&lol;&lol;&lol;&lol;&lol;&lol;&lol;">]><workbook>&lol2;</workbook>';

  it('refuses one in a workbook part, a relationship part or a document', async () => {
    const inWorkbook = await withParts(await workbook(), {
      'xl/workbook.xml': () => billionLaughs,
    });
    await expectInvalid(() => parseXlsx(inWorkbook), 'unsafe');
    const inRels = await withParts(await workbook(), {
      '_rels/.rels': (xml) => xml.replace('?>', '?><!DOCTYPE r [<!ENTITY a "b">]>'),
    });
    await expectInvalid(() => parseXlsx(inRels), 'unsafe');
    const inDocument = await withParts(await document(), {
      'word/document.xml': (xml) => xml.replace('?>', '?><!DOCTYPE d [<!ENTITY a "b">]>'),
    });
    await expectInvalid(() => parseDocx(inDocument), 'unsafe');
  });

  it('accepts one in an image, which is never parsed as XML', async () => {
    const svg = '<?xml version="1.0"?><!DOCTYPE svg PUBLIC "-//W3C//DTD SVG 1.1//EN" "x"><svg/>';
    const withSvg = await withParts(await workbook(), { 'xl/media/image1.svg': () => svg });
    expect((await parseXlsx(withSvg)).sheets).toHaveLength(2);
  });
});

/** Insert markup into the first worksheet of a real workbook, before `before`. */
const inSheet = async (markup: string, before: string): Promise<Buffer> =>
  withParts(await workbook(), {
    'xl/worksheets/sheet1.xml': (xml) => xml.replace(before, `${markup}${before}`),
  });

describe('workbooks that declare more cells than the limit', () => {
  it('refuses a sheet of ten million declared cells: one merged range', async () => {
    const sheet = await inSheet(
      '<mergeCells count="1"><mergeCell ref="A2:J1000001"/></mergeCells>',
      '<pageMargins',
    );
    const error = await expectLimit(() => parseXlsx(sheet), 'cells');
    expect(error.actual).toBeGreaterThanOrEqual(10_000_000);
    expect(error.message).toMatch(/^The workbook has at least 10,000,00\d cells/);
  });

  // a validation's or a name's range is no cells to the reader: ExcelJS is not given them, and
  // only stored cells count (the real-file run, report 2)
  it('reads ten million cells of data validation, and a named range of as many, quickly', async () => {
    const started = cpuStart();
    const validated = await inSheet(
      '<dataValidations count="1"><dataValidation type="whole" sqref="B2 A3:J1000002"><formula1>0</formula1></dataValidation></dataValidations>',
      '<pageMargins',
    );
    expect((await parseXlsx(validated)).sheets.length).toBeGreaterThan(0);
    const named = await withParts(await workbook(), {
      'xl/workbook.xml': (xml) =>
        xml.replace(
          '</workbook>',
          '<definedNames><definedName name="All">Inputs!$A$1:$J$1000000</definedName></definedNames></workbook>',
        ),
    });
    expect((await parseXlsx(named)).sheets).toHaveLength(2);
    expect(cpuMsSince(started)).toBeLessThan(10_000);
  });

  it('accepts whole-column names and far-away cells, which cost the reader nothing', async () => {
    const named = await withParts(await workbook(), {
      'xl/workbook.xml': (xml) =>
        xml.replace(
          '</workbook>',
          '<definedNames><definedName name="Columns">Inputs!$A:$J</definedName></definedNames></workbook>',
        ),
    });
    expect((await parseXlsx(named)).sheets).toHaveLength(2);
  });

  it('counts ordinary cells and sheets against the limits it is given', async () => {
    const file = await workbook();
    const cells = await expectLimit(() => parseXlsx(file, limits({ cells: 3 })), 'cells');
    expect(cells.actual).toBe(4);
    await expectLimit(() => parseXlsx(file, limits({ sheets: 1 })), 'sheets');
    expect((await parseXlsx(file, limits({ cells: 4, sheets: 2 }))).sheets).toHaveLength(2);
  });
});

describe('documents', () => {
  it('counts paragraphs against the limit', async () => {
    const file = await document();
    await expectLimit(() => parseDocx(file, limits({ paragraphs: 1 })), 'paragraphs');
    expect((await parseDocx(file, limits({ paragraphs: 2 }))).blocks).toHaveLength(2);
  });

  it('refuses a document whose XML is not well formed', async () => {
    const broken = await withParts(await document(), {
      'word/document.xml': (xml) => xml.replace('</w:body>', '</w:bod>'),
    });
    await expectInvalid(() => parseDocx(broken), 'damaged');
  });
});

describe('files that are not what they claim', () => {
  it('names an old binary or password-protected Office file as such', async () => {
    const ole = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, ...zeros(504)]);
    const error = await expectInvalid(() => parseXlsx(ole), 'not-a-package');
    expect(error.message).toMatch(/password-protected/);
    await expectInvalid(() => parseXlsx(Buffer.from('name,amount\nrent,100\n')), 'not-a-package');
  });

  it('tells a document from a workbook', async () => {
    await expectInvalid(async () => parseXlsx(await document()), 'wrong-kind');
    await expectInvalid(async () => parseDocx(await workbook()), 'wrong-kind');
  });

  it('refuses a file cut short, a fake end record, or a wrong checksum as damaged', async () => {
    const file = await workbook();
    await expectInvalid(() => parseXlsx(file.subarray(0, file.length - 10)), 'damaged');
    const fakeEnd = buildZip([part('xl/workbook.xml')], 'PK\u0005\u0006 hidden');
    await expectInvalid(() => parseXlsx(fakeEnd), 'damaged');
    const wrongCrc = buildZip([{ ...part('xl/workbook.xml'), declaredCrc: 1 }]);
    const error = await expectInvalid(() => parseXlsx(wrongCrc), 'damaged');
    expect(error.message).toBe('The file is damaged: a part does not match its checksum.');
  });

  it('refuses bytes hidden after a part’s deflate stream, inside its compressed size', async () => {
    const hidden = { ...part('xl/workbook.xml'), trailing: Buffer.from('hidden payload') };
    const error = await expectInvalid(() => parseXlsx(buildZip([hidden])), 'damaged');
    expect(error.message).toBe(
      'The file is damaged: a part holds bytes after its compressed data ends.',
    );
    // nor is it carried into a stamped copy, whose other parts pass through as bytes
    const file = await workbook();
    const zip = await JSZip.loadAsync(file);
    const entries: RawEntry[] = await Promise.all(
      Object.keys(zip.files).map(async (name) => ({
        name,
        content: await must(zip.file(name), 'the part').async('uint8array'),
        ...(name === 'xl/workbook.xml' ? { trailing: Buffer.from('hidden payload') } : {}),
      })),
    );
    const stamp = {
      versionId: 1,
      fileId: 1,
      fileName: 'f.xlsx',
      label: 'Main 1',
      sha256: '',
      downloadedAt: '',
    };
    await expectInvalid(() => stampPackage(buildZip(entries), stamp), 'damaged');
  });

  it('refuses encryption, unusual compression and ZIP64 as unsupported', async () => {
    await expectInvalid(() => parseXlsx(buildZip([{ ...part('a.xml'), flags: 1 }])), 'unsupported');
    await expectInvalid(
      () => parseXlsx(buildZip([{ ...part('a.xml'), method: 12 }])),
      'unsupported',
    );
    const zip64 = buildZip([part('a.xml')]);
    zip64.writeUInt16LE(0xffff, endRecordOffset(zip64) + 10);
    await expectInvalid(() => parseXlsx(zip64), 'unsupported');
    // it tells the person what to do: Excel or Word writes the file without ZIP64
    await expect(parseXlsx(zip64)).rejects.toThrow(/save it, and upload the saved copy/);
  });

  it('wraps what the workbook reader cannot read in a plain message', async () => {
    // a conditional format whose style does not exist makes ExcelJS throw a TypeError
    const garbled = await withParts(await workbook(), {
      'xl/worksheets/sheet1.xml': (xml) =>
        xml.replace(
          '<pageMargins',
          '<conditionalFormatting sqref="A1"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>0</formula></cfRule></conditionalFormatting><pageMargins',
        ),
    });
    const error = await expectInvalid(() => parseXlsx(garbled), 'damaged');
    // what ExcelJS said may quote the file, so it is not attached
    expect(error.cause).toBeUndefined();
    expect(error.message).toMatch(/^The workbook cannot be read./);
  });
});

describe('every reader goes through the same guard', () => {
  // a part that declares more than the part limit: refused from its declaration, before inflating
  const bomb = buildZip([
    { ...part('xl/workbook.xml'), declaredSize: DEFAULT_LIMITS.partBytes + 1 },
  ]);
  const readers: Array<[string, () => Promise<unknown>]> = [
    ['parseXlsx', () => parseXlsx(bomb)],
    ['parseDocx', () => parseDocx(bomb)],
    ['xlsxEngine.parse', () => xlsxEngine.parse(bomb)],
    ['docxEngine.parse', () => docxEngine.parse(bomb)],
    ['readStamp', () => readStamp(bomb, { secret: 'stamp secret' })],
    [
      'stampPackage',
      () =>
        stampPackage(
          bomb,
          {
            versionId: 1,
            fileId: 1,
            fileName: 'x.xlsx',
            label: 'Main version 1',
            sha256: '0'.repeat(64),
            downloadedAt: '2026-12-10T00:00:00Z',
          },
          { secret: 'stamp secret' },
        ),
    ],
  ];
  it.each(readers)('%s refuses a bomb', async (_name, read) => {
    await expectLimit(read, 'partBytes');
  });
});
