/**
 * A cell's named cell style (its xf's xfId: "Bad", "Heading 1") goes with the
 * format the draft gave it (eleventh review, minor): the style of that name
 * in Main's file, or the draft's brought in when Main has none, never Normal
 * in its place. Nothing is then named as not carried.
 */
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';

const F0 = '<font><sz val="11"/><name val="Calibri"/></font>';
const FB = '<font><b/><sz val="11"/><name val="Calibri"/></font>';
const FBAD = '<font><sz val="11"/><color rgb="FF9C0006"/><name val="Calibri"/></font>';
const FL = [
  '<fill><patternFill patternType="none"/></fill>',
  '<fill><patternFill patternType="gray125"/></fill>',
];
const FLBAD =
  '<fill><patternFill patternType="solid"><fgColor rgb="FFFFC7CE"/><bgColor indexed="64"/></patternFill></fill>';
const XF0 = '<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>';
const NORMAL = '<cellStyle name="Normal" xfId="0" builtinId="0"/>';

const list = (name: string, items: string[]) =>
  `<${name} count="${items.length}">${items.join('')}</${name}>`;

function stylesXml(parts: {
  fonts: string[];
  fills: string[];
  styleXfs: string[];
  xfs: string[];
  styles: string[];
}): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${list('fonts', parts.fonts)}${list('fills', parts.fills)}<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>${list('cellStyleXfs', parts.styleXfs)}${list('cellXfs', parts.xfs)}${list('cellStyles', parts.styles)}<dxfs count="0"/></styleSheet>`;
}

/** A workbook with "S" holding values, its styles as given and the style index of a few cells set. */
async function book(styles: string, cellStyles: Record<string, number> = {}): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  const sheet = wb.addWorksheet('S');
  for (let r = 1; r <= 4; r++) sheet.getCell(`B${r}`).value = r;
  const zip = await JSZip.loadAsync(Buffer.from(await wb.xlsx.writeBuffer()));
  zip.file('xl/styles.xml', styles);
  const path = 'xl/worksheets/sheet1.xml';
  let xml = (await zip.file(path)?.async('string')) ?? '';
  xml = xml.replace(/ s="\d+"/g, '');
  for (const [ref, s] of Object.entries(cellStyles))
    xml = xml.replace(`<c r="${ref}"`, `<c r="${ref}" s="${s}"`);
  zip.file(path, xml);
  return zip.generateAsync({ type: 'nodebuffer' });
}

/** The named style of a cell in a written file: its xf's xfId, through cellStyles. */
async function namedStyleOf(bytes: Buffer, ref: string): Promise<string | undefined> {
  const zip = await JSZip.loadAsync(bytes);
  const sheet = (await zip.file('xl/worksheets/sheet1.xml')?.async('string')) ?? '';
  const styles = (await zip.file('xl/styles.xml')?.async('string')) ?? '';
  const s = Number(new RegExp(`<c r="${ref}"[^>]*? s="(\\d+)"`).exec(sheet)?.[1] ?? 0);
  const xfs = /<cellXfs[^>]*>([^]*?)<\/cellXfs>/.exec(styles)?.[1] ?? '';
  const xf = [...xfs.matchAll(/<xf\b[^>]*/g)][s]?.[0] ?? '';
  const xfId = /xfId="(\d+)"/.exec(xf)?.[1] ?? '0';
  return new RegExp(`<cellStyle name="([^"]+)" xfId="${xfId}"`).exec(styles)?.[1];
}

const BASE = stylesXml({ fonts: [F0], fills: FL, styleXfs: [XF0], xfs: [XF0], styles: [NORMAL] });
const BAD_STYLE_XF = '<xf numFmtId="0" fontId="1" fillId="2" borderId="0"/>';
const BAD = '<cellStyle name="Bad" xfId="1" builtinId="27"/>';
const DRAFT = stylesXml({
  fonts: [F0, FBAD],
  fills: [...FL, FLBAD],
  styleXfs: [XF0, BAD_STYLE_XF],
  xfs: [XF0, '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="1"/>'],
  styles: [NORMAL, BAD],
});

async function merged(main: Buffer, draft: Buffer) {
  const base = await book(BASE);
  const [b, m, d] = await Promise.all([base, main, draft].map(async (f) => xlsxEngine.parse(f)));
  const result = xlsxEngine.merge(b, m, d, {});
  expect(result.conflicts).toEqual([]);
  const written = await result.write({ base, main, branch: draft });
  const check = result.selfCheck(await xlsxEngine.parse(written.buffer));
  return { buffer: written.buffer, notCarried: check.notCarried ?? [] };
}

describe('a named cell style the draft gave a cell', () => {
  it('is brought into Main’s file when Main has none of that name', async () => {
    const main = await book(
      stylesXml({
        fonts: [F0, FB],
        fills: FL,
        styleXfs: [XF0],
        xfs: [XF0, '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>'],
        styles: [NORMAL],
      }),
      { B2: 1 },
    );
    const written = await merged(main, await book(DRAFT, { B3: 1 }));
    expect(await namedStyleOf(written.buffer, 'B3')).toBe('Bad');
    expect(await namedStyleOf(written.buffer, 'B2')).toBe('Normal');
    expect(written.notCarried).toEqual([]);
  });

  it('is Main’s style of that name, wherever Main’s list has it', async () => {
    const main = await book(
      stylesXml({
        fonts: [F0, FB, FBAD],
        fills: [...FL, FLBAD],
        // Main's "Bad" is its third named style, after a "Good"
        styleXfs: [XF0, XF0, '<xf numFmtId="0" fontId="2" fillId="2" borderId="0"/>'],
        xfs: [XF0, '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>'],
        styles: [
          NORMAL,
          '<cellStyle name="Good" xfId="1" builtinId="26"/>',
          '<cellStyle name="Bad" xfId="2" builtinId="27"/>',
        ],
      }),
      { B2: 1 },
    );
    const written = await merged(main, await book(DRAFT, { B3: 1 }));
    expect(await namedStyleOf(written.buffer, 'B3')).toBe('Bad');
    expect(written.notCarried).toEqual([]);
  });
});

// --- both sides add named cell styles (the sixteenth review, should 1) --------------------------

const FINPUT = '<font><sz val="11"/><color rgb="FF3F3F76"/><name val="Calibri"/></font>';
const FLINPUT =
  '<fill><patternFill patternType="solid"><fgColor rgb="FFFFCC99"/></patternFill></fill>';
const FCALC = '<font><b/><sz val="11"/><color rgb="FFFA7D00"/><name val="Calibri"/></font>';
const FLCALC =
  '<fill><patternFill patternType="solid"><fgColor rgb="FFF2F2F2"/></patternFill></fill>';
const STYLE_XF1 = '<xf numFmtId="0" fontId="1" fillId="2" borderId="0"/>';
const XF1 = '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="1"/>';

/** Base's styles with one built-in style added, as Excel adds it when a cell is given it. */
const withStyle = (font: string, fill: string, style: string, normal = NORMAL) =>
  stylesXml({
    fonts: [F0, font],
    fills: [...FL, fill],
    styleXfs: [XF0, STYLE_XF1],
    xfs: [XF0, XF1],
    styles: [normal, style],
  });

async function mergedWithLost(main: Buffer, draft: Buffer) {
  const base = await book(BASE);
  const [b, m, d] = await Promise.all([base, main, draft].map(async (f) => xlsxEngine.parse(f)));
  const result = xlsxEngine.merge(b, m, d, {});
  expect(result.conflicts).toEqual([]);
  const written = await result.write({ base, main, branch: draft });
  const check = result.selfCheck(await xlsxEngine.parse(written.buffer));
  return { buffer: written.buffer, lost: written.lost ?? [], check };
}

describe('named cell styles both sides added (the sixteenth review, should 1)', () => {
  it('Main gives B2 "Input", the draft gives B3 "Calculation": both styles, nothing lost', async () => {
    const main = await book(
      withStyle(FINPUT, FLINPUT, '<cellStyle name="Input" xfId="1" builtinId="20"/>'),
      { B2: 1 },
    );
    const draft = await book(
      withStyle(FCALC, FLCALC, '<cellStyle name="Calculation" xfId="1" builtinId="22"/>'),
      { B3: 1 },
    );
    const out = await mergedWithLost(main, draft);
    expect(out.lost).toEqual([]);
    expect(out.check.ok).toBe(true);
    expect(await namedStyleOf(out.buffer, 'B2')).toBe('Input');
    expect(await namedStyleOf(out.buffer, 'B3')).toBe('Calculation');
  });

  it('the draft changes Normal while Main adds "Input": the draft’s change is still named as lost', async () => {
    const main = await book(
      withStyle(FINPUT, FLINPUT, '<cellStyle name="Input" xfId="1" builtinId="20"/>'),
      { B2: 1 },
    );
    const draft = await book(
      stylesXml({
        fonts: [F0, FB],
        fills: FL,
        styleXfs: ['<xf numFmtId="0" fontId="1" fillId="0" borderId="0"/>'],
        xfs: [XF0],
        styles: [NORMAL],
      }),
    );
    const out = await mergedWithLost(main, draft);
    expect(out.lost.some((line) => line.includes('named cell styles'))).toBe(true);
  });
});
