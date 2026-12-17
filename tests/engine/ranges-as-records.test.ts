/**
 * Ranges as records, everywhere a range is stored (the eighteenth review).
 *
 * Must 2: each range inside a formula covers the records, whatever else
 * the formula says. A side's own edit to the text (a wrapper, a constant) is
 * merged as text. A range a side lengthened or shortened keeps that side's
 * intent and still takes in rows the other side inserted strictly inside it.
 * Must 3 and should 4: names, conditional formats, validations, charts,
 * tables, and totals on another sheet follow the records the same way, and
 * the self-check holds every one of them to it. The rest of the round's
 * workbook items close the file: a typed decision on a keyed sheet (should 5),
 * a sort against inserts (should 8, minor 11), sorted dates in an approximate
 * lookup (should 9), and the same new key added by both sides (should 10).
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { must } from '../../src/engine/common/must';
import { pivotBook } from './builders/pivot-book';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { tableBook } from './builders/table-book';
import { buildZip } from './builders/zip';

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml';

type Cell = number | string | null | { f: string; v?: number } | { date: number };
interface Sheet {
  name: string;
  rows: Cell[][];
  /** worksheet XML after sheetData: conditional formats, validations */
  tail?: string;
}

const esc = (text: string) =>
  text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const letter = (c: number) => String.fromCharCode(64 + c);

function sheetXml(sheet: Sheet): string {
  const rows = sheet.rows
    .map((row, i) => {
      const cells = row
        .map((v, j) => {
          const ref = `${letter(j + 1)}${i + 1}`;
          if (v === null || v === '') return '';
          if (typeof v === 'number') return `<c r="${ref}"><v>${v}</v></c>`;
          if (typeof v === 'string')
            return `<c r="${ref}" t="inlineStr"><is><t>${esc(v)}</t></is></c>`;
          if ('date' in v) return `<c r="${ref}" s="1"><v>${v.date}</v></c>`;
          return `<c r="${ref}"><f>${esc(v.f)}</f>${v.v === undefined ? '' : `<v>${v.v}</v>`}</c>`;
        })
        .join('');
      return cells ? `<row r="${i + 1}">${cells}</row>` : '';
    })
    .join('');
  return `${XML}<worksheet xmlns="${MAIN}" xmlns:r="${R}"><sheetData>${rows}</sheetData>${sheet.tail ?? ''}</worksheet>`;
}

/** A workbook of `sheets`, with defined names; sheet 1 may carry a chart whose values read `chart`. */
function xlsx(sheets: Sheet[], names: Record<string, string> = {}, chart?: string): Buffer {
  const overrides = [
    `<Override PartName="/xl/workbook.xml" ContentType="${CT}.sheet.main+xml"/>`,
    `<Override PartName="/xl/styles.xml" ContentType="${CT}.styles+xml"/>`,
    ...sheets.map(
      (_, i) =>
        `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="${CT}.worksheet+xml"/>`,
    ),
    ...(chart
      ? [
          '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>',
          '<Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>',
        ]
      : []),
  ];
  const definedNames = Object.entries(names)
    .map(([name, formula]) => `<definedName name="${name}">${esc(formula)}</definedName>`)
    .join('');
  const parts = sheets.map((sheet, i) => {
    let content = sheetXml(sheet);
    if (chart && i === 0)
      content = content.replace('</worksheet>', '<drawing r:id="rD"/></worksheet>');
    return { name: `xl/worksheets/sheet${i + 1}.xml`, content };
  });
  const chartParts = chart
    ? [
        {
          name: 'xl/worksheets/_rels/sheet1.xml.rels',
          content: `${XML}<Relationships xmlns="${PR}"><Relationship Id="rD" Type="${R}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`,
        },
        {
          name: 'xl/drawings/drawing1.xml',
          content: `${XML}<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:twoCellAnchor><xdr:from><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>12</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>15</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="${R}" r:id="rC"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`,
        },
        {
          name: 'xl/drawings/_rels/drawing1.xml.rels',
          content: `${XML}<Relationships xmlns="${PR}"><Relationship Id="rC" Type="${R}/chart" Target="../charts/chart1.xml"/></Relationships>`,
        },
        {
          name: 'xl/charts/chart1.xml',
          content: `${XML}<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${R}"><c:chart><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>${chart}</c:f></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`,
        },
      ]
    : [];
  return buildZip([
    {
      name: '[Content_Types].xml',
      content: `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${overrides.join('')}</Types>`,
    },
    {
      name: '_rels/.rels',
      content: `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    },
    {
      name: 'xl/workbook.xml',
      content: `${XML}<workbook xmlns="${MAIN}" xmlns:r="${R}"><sheets>${sheets
        .map((s, i) => `<sheet name="${s.name}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`)
        .join(
          '',
        )}</sheets>${definedNames ? `<definedNames>${definedNames}</definedNames>` : ''}<calcPr calcId="191029"/></workbook>`,
    },
    {
      name: 'xl/_rels/workbook.xml.rels',
      content: `${XML}<Relationships xmlns="${PR}">${sheets
        .map(
          (_, i) =>
            `<Relationship Id="rId${i + 1}" Type="${R}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`,
        )
        .join('')}<Relationship Id="rIdS" Type="${R}/styles" Target="styles.xml"/></Relationships>`,
    },
    {
      name: 'xl/styles.xml',
      content: `${XML}<styleSheet xmlns="${MAIN}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs><dxfs count="1"><dxf><font><b/></font></dxf></dxfs></styleSheet>`,
    },
    ...parts,
    ...chartParts,
  ]);
}

async function merge(base: Buffer, main: Buffer, draft: Buffer, resolutions = {}) {
  const [b, m, d] = await Promise.all([base, main, draft].map((file) => xlsxEngine.parse(file)));
  const result = xlsxEngine.merge(b, m, d, resolutions);
  if (result.unresolved.length) return { result, written: undefined, check: undefined };
  const written = await result.write({ base, main, branch: draft });
  const check = result.selfCheck(await xlsxEngine.parse(written.buffer));
  return { result, written, check, model: await xlsxEngine.parse(written.buffer) };
}

/** What a sheet of a written file holds at an address: its formula and value. */
async function at(buffer: Buffer, sheet: number, address: string) {
  const xml = await must(
    (await JSZip.loadAsync(buffer)).file(`xl/worksheets/sheet${sheet}.xml`),
    'a sheet',
  ).async('string');
  const cell = new RegExp(`<c r="${address}"[^>]*>([\\s\\S]*?)</c>`).exec(xml)?.[1] ?? '';
  const formula = /<f[^>]*>([^<]*)<\/f>/.exec(cell)?.[1];
  const value = /<v>([^<]*)<\/v>/.exec(cell)?.[1];
  return {
    formula: formula?.replace(/&amp;/g, '&'),
    value: value === undefined ? undefined : Number(value),
  };
}

const part = async (buffer: Buffer, name: string) =>
  must((await JSZip.loadAsync(buffer)).file(name), name).async('string');

type Rec = [string, number];
const PEOPLE: Rec[] = [
  ['Alice', 100],
  ['Bob', 200],
  ['Carol', 300],
  ['Dave', 400],
];
const ZED: Rec = ['Zed', 5000];

/** Sheet S: a header, the records, a gap, and "Total" over B2:B(last) as `total` writes it. */
function block(records: Rec[], total?: (range: string) => string, extra: Cell[][] = []): Cell[][] {
  const rows: Cell[][] = [['Name', 'Amount'], ...records.map(([n, a]): Cell[] => [n, a])];
  if (total) {
    const sum = records.reduce((s, [, a]) => s + a, 0);
    rows.push([], ['Total', { f: total(`B2:B${records.length + 1}`), v: sum }]);
  }
  return [...rows, ...extra];
}
const one = (rows: Cell[][], tail = '', names: Record<string, string> = {}, chart?: string) =>
  xlsx([{ name: 'S', rows, tail }], names, chart);
const sum = (range: string) => `SUM(${range})`;
const desc = (records: Rec[]) => records.toSorted((x, y) => y[1] - x[1]);

const totals = (records: Rec[]): Cell[][] => [
  ...block(records),
  [],
  ['Col', { f: 'SUM(B:B)', v: 0 }, { f: 'SUM(B2:B1000)', v: 0 }],
];

const rangedBook = (records: Rec[], end = records.length + 1) =>
  one(block(records), tail(end), { Amounts: `S!$B$2:$B$${end}` }, `S!$B$2:$B$${end}`);

const tail = (end: number) =>
  `<conditionalFormatting sqref="B2:B${end}"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>250</formula></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation type="whole" sqref="B2:B${end}"><formula1>0</formula1></dataValidation></dataValidations>`;

const withTotal = async (file: Buffer, total: number) => {
  const zip = await JSZip.loadAsync(file);
  const xml = await must(zip.file('xl/worksheets/sheet1.xml'), 'sheet 1').async('string');
  zip.file(
    'xl/worksheets/sheet1.xml',
    xml.replace('</row>', `<c r="E1"><f>SUM(Table1[Amt])</f><v>${total}</v></c></row>`),
  );
  return zip.generateAsync({ type: 'nodebuffer' });
};

/** Sheet S with a filter over the header and the records. */
const withFilter = (records: Rec[]) =>
  one(block(records), `<autoFilter ref="A1:B${records.length + 1}"/>`);

const keyed = (rows: Array<[string, string, number]>) =>
  one([['id', 'name', 'amount'], ...rows.map(([i, n, a]): Cell[] => [i, n, a])]);

describe('each range inside a formula covers the records (must 2)', () => {
  it('a wrapper one side added is merged as text; the range takes in the other side’s insert', async () => {
    const out = await merge(
      one(block(PEOPLE, sum)),
      one(block([...PEOPLE.slice(0, 3), ZED, PEOPLE[3]], sum)),
      one(block(PEOPLE.slice(0, 3), (r) => `ROUND(SUM(${r}),0)`)),
    );
    expect(out.result.conflicts).toEqual([]);
    const cell = await at(must(out.written, 'a written file').buffer, 1, 'B7');
    expect(cell).toEqual({ formula: 'ROUND(SUM(B2:B5),0)', value: 5600 });
    expect(out.check?.residue).toEqual([]);
  });

  it('a constant one side changed, against the other side’s sort and insert: every record, the new constant', async () => {
    const out = await merge(
      one(block(PEOPLE, sum)),
      one(block([...PEOPLE.slice(0, 3), ZED, PEOPLE[3]], sum)),
      one(block(desc(PEOPLE), (r) => `SUM(${r})*1.1`)),
    );
    expect(out.result.conflicts).toEqual([]);
    const cell = await at(must(out.written, 'a written file').buffer, 1, 'B8');
    expect(cell.formula).toBe('SUM(B2:B6)*1.1');
    expect(cell.value).toBeCloseTo(6600);
    expect(out.check?.residue).toEqual([]);
  });

  it('a range one side shortened keeps that side’s intent and takes in a row inserted strictly inside it', async () => {
    // the draft leaves Dave out of the total; Main inserts Zed after Alice
    const base = PEOPLE;
    const out = await merge(
      one(block(base, sum)),
      one(block([PEOPLE[0], ZED, ...PEOPLE.slice(1)], sum)),
      one([...block(base).slice(0, 5), [], ['Total', { f: 'SUM(B2:B4)', v: 600 }]]),
    );
    expect(out.result.conflicts).toEqual([]);
    expect(await at(must(out.written, 'a written file').buffer, 1, 'B8')).toEqual({
      formula: 'SUM(B2:B5)',
      value: 5600,
    });
    expect(out.check?.residue).toEqual([]);
  });

  // the nineteenth review, minor 1: a record inserted at the end a side moved, between a record its
  // range keeps and one it let go, may belong on either side of that end: asked, each answer checked
  it.each([
    [
      'Main ends the total at Carol; the draft inserts Zed before Dave',
      'B2:B4',
      3,
      'SUM(B2:B4)',
      600,
    ],
    [
      'Main starts the total at Bob; the draft inserts Zed before Bob',
      'B3:B5',
      1,
      'SUM(B4:B6)',
      900,
    ],
  ])('%s: asked', async (_what, range, after, mainFormula, mainValue) => {
    const short = PEOPLE.filter((_, k) => k + 2 >= Number(range[1]) && k + 2 <= Number(range[4]));
    const mainTotal = short.reduce((total, [, a]) => total + a, 0);
    const files = [
      one(block(PEOPLE, sum)),
      one([...block(PEOPLE).slice(0, 5), [], ['Total', { f: `SUM(${range})`, v: mainTotal }]]),
      one(block([...PEOPLE.slice(0, after), ZED, ...PEOPLE.slice(after)], sum)),
    ] as const;
    const asked = await merge(...files);
    expect(asked.result.conflicts.map((c) => c.kind)).toEqual(['cell']);
    // the twentieth review, minor: the question names the record in doubt
    expect(asked.result.conflicts[0].description).toContain(
      `The draft inserted row ${after + 2} (“Zed”) at the end Main moved this formula’s range to`,
    );
    const id = asked.result.conflicts[0].id;
    for (const [choice, formula, value] of [
      ['main', mainFormula, mainValue],
      ['branch', 'SUM(B2:B6)', 6000],
    ] as const) {
      const out = await merge(...files, { [id]: choice });
      expect(await at(must(out.written, 'a written file').buffer, 1, 'B8')).toEqual({
        formula,
        value,
      });
      expect(out.check?.residue).toEqual([]);
    }
  });

  it('a record inserted between two a shortened range keeps is taken in unasked', async () => {
    const out = await merge(
      one(block(PEOPLE, sum)),
      one([...block(PEOPLE).slice(0, 5), [], ['Total', { f: 'SUM(B2:B4)', v: 600 }]]),
      one(block([PEOPLE[0], ZED, ...PEOPLE.slice(1)], sum)),
    );
    expect(out.result.conflicts).toEqual([]);
    expect(await at(must(out.written, 'a written file').buffer, 1, 'B8')).toEqual({
      formula: 'SUM(B2:B5)',
      value: 5600,
    });
  });

  it('a total on another sheet over a sorted block follows the records (should 4)', async () => {
    const book = (records: Rec[]) =>
      xlsx([
        { name: 'S', rows: block(records) },
        { name: 'T', rows: [['Total', { f: `SUM(S!B2:B${records.length + 1})`, v: 0 }]] },
      ]);
    const out = await merge(
      book(PEOPLE),
      book([...PEOPLE.slice(0, 2), ZED, ...PEOPLE.slice(2)]),
      xlsx([
        { name: 'S', rows: block(desc(PEOPLE)) },
        { name: 'T', rows: [['Total', { f: 'SUM(S!B2:B5)', v: 1000 }]] },
      ]),
    );
    expect(out.result.conflicts).toEqual([]);
    expect(await at(must(out.written, 'a written file').buffer, 2, 'B1')).toEqual({
      formula: 'SUM(S!B2:B6)',
      value: 6000,
    });
    expect(out.check?.residue).toEqual([]);
  });

  it('a whole column and an open-ended range stay as written, and nothing is refused', async () => {
    const out = await merge(
      one(totals(PEOPLE)),
      one(totals([...PEOPLE.slice(0, 2), ZED, ...PEOPLE.slice(2)])),
      one(totals(desc(PEOPLE))),
    );
    expect(out.result.conflicts).toEqual([]);
    const buffer = must(out.written, 'a written file').buffer;
    const row = 8;
    expect(await at(buffer, 1, `B${row}`)).toMatchObject({ formula: 'SUM(B:B)' });
    expect(await at(buffer, 1, `C${row}`)).toMatchObject({ formula: 'SUM(B2:B1000)' });
    expect(out.check?.residue).toEqual([]);
  });
});

describe('every place a range is stored follows the records (must 3)', () => {
  it('the draft sorts, Main inserts inside: the name, the rule, the validation and the chart cover every record', async () => {
    const out = await merge(
      rangedBook(PEOPLE),
      rangedBook([...PEOPLE.slice(0, 2), ZED, ...PEOPLE.slice(2)]),
      rangedBook(desc(PEOPLE)),
    );
    expect(out.result.conflicts).toEqual([]);
    const buffer = must(out.written, 'a written file').buffer;
    expect(await part(buffer, 'xl/workbook.xml')).toContain('S!$B$2:$B$6');
    const sheet = await part(buffer, 'xl/worksheets/sheet1.xml');
    expect(sheet).toContain('<conditionalFormatting sqref="B2:B6">');
    expect(sheet).toMatch(/<dataValidation [^>]*sqref="B2:B6"/);
    expect(await part(buffer, 'xl/charts/chart1.xml')).toContain('<c:f>S!$B$2:$B$6</c:f>');
    expect(out.check?.residue).toEqual([]);
  });

  it('Main sorts, the draft inserts before the last record: the same', async () => {
    const out = await merge(
      rangedBook(PEOPLE),
      rangedBook(desc(PEOPLE)),
      rangedBook([...PEOPLE.slice(0, 3), ZED, PEOPLE[3]]),
    );
    expect(out.result.conflicts).toEqual([]);
    const buffer = must(out.written, 'a written file').buffer;
    expect(await part(buffer, 'xl/workbook.xml')).toContain('S!$B$2:$B$6');
    expect(await part(buffer, 'xl/worksheets/sheet1.xml')).toContain('sqref="B2:B6"');
    expect(out.check?.residue).toEqual([]);
  });

  it('the self-check names a defined name left short of a record (the invariant)', async () => {
    const [base, main, draft] = [
      rangedBook(PEOPLE),
      rangedBook([...PEOPLE.slice(0, 2), ZED, ...PEOPLE.slice(2)]),
      rangedBook(desc(PEOPLE)),
    ];
    const out = await merge(base, main, draft);
    const zip = await JSZip.loadAsync(must(out.written, 'a written file').buffer);
    const workbook = await must(zip.file('xl/workbook.xml'), 'the workbook').async('string');
    zip.file('xl/workbook.xml', workbook.replace('S!$B$2:$B$6', 'S!$B$2:$B$5'));
    const broken = await zip.generateAsync({ type: 'nodebuffer' });
    const check = out.result.selfCheck(await xlsxEngine.parse(broken));
    expect(check.ok).toBe(false);
  });

  // the twentieth review, minor (r02 case A): a right filter is said nothing of; a wrong one is residue
  it('a filter over a record one side added past the other side’s deleted end: no note when right, residue when short', async () => {
    const [base, main, draft] = [
      withFilter(PEOPLE),
      withFilter([...PEOPLE.slice(0, 3), ZED, PEOPLE[3]]),
      withFilter(PEOPLE.slice(0, 3)),
    ];
    const out = await merge(base, main, draft);
    const written = must(out.written, 'a written file').buffer;
    expect(await part(written, 'xl/worksheets/sheet1.xml')).toContain('<autoFilter ref="A1:B5"/>');
    expect(out.check?.ok).toBe(true);
    expect(out.check?.notCarried ?? []).toEqual([]);
    const zip = await JSZip.loadAsync(written);
    const sheet = await part(written, 'xl/worksheets/sheet1.xml');
    zip.file('xl/worksheets/sheet1.xml', sheet.replace('A1:B5"/>', 'A1:B4"/>'));
    const short = await zip.generateAsync({ type: 'nodebuffer' });
    const check = out.result.selfCheck(await xlsxEngine.parse(short));
    expect(check.ok).toBe(false);
    expect(check.residue.join(' ')).toContain('filter on “S”');
  });

  it('an Excel table over the block, read by a structured reference, covers every record', async () => {
    const rows: Array<[string, number]> = [
      ['a', 1],
      ['b', 2],
      ['c', 3],
      ['d', 4],
    ];
    const out = await merge(
      await withTotal(tableBook({ rows }), 10),
      await withTotal(tableBook({ rows: [...rows.slice(0, 2), ['z', 50], ...rows.slice(2)] }), 60),
      await withTotal(tableBook({ rows: rows.toReversed() }), 10),
    );
    expect(out.result.conflicts).toEqual([]);
    const buffer = must(out.written, 'a written file').buffer;
    expect(await part(buffer, 'xl/tables/table1.xml')).toMatch(/ ref="A1:B6"/);
    expect(await at(buffer, 1, 'E1')).toEqual({ formula: 'SUM(Table1[Amt])', value: 60 });
    expect(out.check?.residue).toEqual([]);
  });
});

/**
 * `rangedBook` with a total under the records, over the same range; the
 * chart's anchor moved up by the records the version deleted, as Excel moves it.
 */
const totalledBook = async (records: Rec[], deleted = PEOPLE.length - records.length) => {
  const end = records.length + 1;
  const range = `S!$B$2:$B$${end}`;
  const zip = await JSZip.loadAsync(one(block(records, sum), tail(end), { Amounts: range }, range));
  const drawing = await must(zip.file('xl/drawings/drawing1.xml'), 'the drawing').async('string');
  const to = 15 - deleted;
  zip.file(
    'xl/drawings/drawing1.xml',
    drawing.replace('<xdr:row>15</xdr:row>', `<xdr:row>${to}</xdr:row>`),
  );
  return zip.generateAsync({ type: 'nodebuffer' });
};

describe('a sort on one side against an edge record deleted on the other (the nineteenth review, must 1)', () => {
  const cases: Array<[string, Rec[], Rec[]]> = [
    ['the draft sorts, Main deletes the last record', PEOPLE.slice(0, 3), desc(PEOPLE)],
    ['Main sorts, the draft deletes the last record', desc(PEOPLE), PEOPLE.slice(0, 3)],
    ['the draft sorts, Main deletes the first record', PEOPLE.slice(1), desc(PEOPLE)],
    [
      'the draft moves the first record to the end, Main deletes it',
      PEOPLE.slice(1),
      [...PEOPLE.slice(1), PEOPLE[0]],
    ],
    [
      'the draft moves the last record to the top, Main deletes it',
      PEOPLE.slice(0, 3),
      [PEOPLE[3], ...PEOPLE.slice(0, 3)],
    ],
  ];
  it.each(cases)(
    '%s: no question, and every range covers the records left',
    async (_, main, draft) => {
      const out = await merge(
        await totalledBook(PEOPLE),
        await totalledBook(main),
        await totalledBook(draft),
      );
      expect(out.result.conflicts).toEqual([]);
      const written = must(out.written, 'a written file');
      expect(written.lost, JSON.stringify(written.lost)).toBeUndefined();
      const buffer = written.buffer;
      const left = PEOPLE.filter(
        ([name]) => main.some(([kept]) => kept === name) && draft.some(([kept]) => kept === name),
      );
      expect(await at(buffer, 1, 'B6')).toEqual({
        formula: 'SUM(B2:B4)',
        value: left.reduce((total, [, amount]) => total + amount, 0),
      });
      expect(await part(buffer, 'xl/workbook.xml')).toContain('S!$B$2:$B$4');
      const sheet = await part(buffer, 'xl/worksheets/sheet1.xml');
      expect(sheet).toContain('<conditionalFormatting sqref="B2:B4">');
      expect(sheet).toMatch(/<dataValidation [^>]*sqref="B2:B4"/);
      expect(await part(buffer, 'xl/charts/chart1.xml')).toContain('<c:f>S!$B$2:$B$4</c:f>');
      expect(out.check?.residue).toEqual([]);
    },
  );

  it('the draft sorts, Main deletes the last record and adds one at the end: every range over every record', async () => {
    const out = await merge(
      await totalledBook(PEOPLE),
      await totalledBook([...PEOPLE.slice(0, 3), ZED], 1),
      await totalledBook(desc(PEOPLE)),
    );
    expect(out.result.conflicts).toEqual([]);
    const written = must(out.written, 'a written file');
    // nothing about the ranges is named lost (the chart's anchor, on a record's row the draft
    // sorted, is a separate question: drawings stay where a sort leaves them)
    expect((written.lost ?? []).filter((line) => !line.includes('drawing'))).toEqual([]);
    expect(await at(written.buffer, 1, 'B7')).toEqual({ formula: 'SUM(B2:B5)', value: 5600 });
    expect(await part(written.buffer, 'xl/workbook.xml')).toContain('S!$B$2:$B$5');
    expect(await part(written.buffer, 'xl/worksheets/sheet1.xml')).toContain('sqref="B2:B5"');
    expect(out.check?.residue).toEqual([]);
  });
});

/** Sheet S of records, and sheet T totalling them. */
const totalledElsewhere = (records: Rec[]) =>
  xlsx([
    { name: 'S', rows: block(records) },
    {
      name: 'T',
      rows: [
        [
          'Total',
          {
            f: `SUM(S!B2:B${records.length + 1})`,
            v: records.reduce((total, [, amount]) => total + amount, 0),
          },
        ],
      ],
    },
  ]);

// the twentieth review, minor (r09 cases J and M): records a sort moved are no records added
describe('a sort against a deleted record says nothing of records added past the end', () => {
  it.each([
    ['Main deletes the first record', PEOPLE.slice(1), 'SUM(S!B2:B4)'],
    ['Main deletes the last and adds one at the end', [...PEOPLE.slice(0, 3), ZED], 'SUM(S!B2:B5)'],
  ])('the draft sorts, %s', async (_what, main, formula) => {
    const out = await merge(
      totalledElsewhere(PEOPLE),
      totalledElsewhere(main),
      totalledElsewhere(desc(PEOPLE)),
    );
    const written = must(out.written, 'a written file');
    expect((await at(written.buffer, 2, 'B1')).formula).toBe(formula);
    expect(out.check?.ok).toBe(true);
    expect(written.notices.join(' ')).not.toMatch(/added past the end/);
  });
});

describe('the record check and the rows’ merge (should 5, 8, 10; minor 11)', () => {
  const BASE: Array<[string, string, number]> = [
    ['A-1', 'Ann', 100],
    ['B-2', 'Bob', 200],
    ['C-3', 'Cat', 300],
    ['D-4', 'Dan', 400],
  ];
  const withAmount = (id: string, amount: number) =>
    BASE.map(([i, n, a]): [string, string, number] => [i, n, i === id ? amount : a]);

  it('a value a person typed for a cell both sides changed is accepted as decided (should 5)', async () => {
    const [base, main, draft] = [
      keyed(BASE),
      keyed(withAmount('B-2', 250)),
      keyed(withAmount('B-2', 260)),
    ];
    const first = await merge(base, main, draft);
    const id = must(first.result.conflicts[0], 'a conflict').id;
    expect(id).toBe('cell|S|3|3');
    const out = await merge(base, main, draft, { [id]: 'custom:275' });
    expect(await at(must(out.written, 'a written file').buffer, 1, 'C3')).toMatchObject({
      value: 275,
    });
    expect(out.check?.residue).toEqual([]);
    expect(out.check?.ok).toBe(true);
  });

  it('the same new key added by both sides with different values is asked; every answer writes what it says (should 10)', async () => {
    const [base, main, draft] = [
      keyed(BASE),
      keyed([...BASE, ['E-5', 'Erin', 500]]),
      keyed([...BASE, ['E-5', 'Erin', 550]]),
    ];
    const first = await merge(base, main, draft);
    expect(first.result.conflicts).toHaveLength(1);
    const conflict = must(first.result.conflicts[0], 'a conflict');
    expect(conflict.description).toMatch(/both added the record “E-5”/);
    const amounts = async (answer: string) => {
      const out = await merge(base, main, draft, { [conflict.id]: answer });
      expect(out.check?.ok).toBe(true);
      const sheet = must(out.model?.sheets[0], 'the merged sheet');
      return Object.values(sheet.cells)
        .filter((cell) => cell.c === 3 && cell.r > 5)
        .map((cell) => cell.value);
    };
    expect(await amounts('main')).toEqual([500]);
    expect(await amounts('branch')).toEqual([550]);
    expect((await amounts('both')).toSorted()).toEqual([500, 550]);
  });

  it('a sort against inserts combines: no rows replaced, every record once, nothing said of both adding rows (should 8, minor 11)', async () => {
    const eight: Rec[] = 'ABCDEFGH'.split('').map((n, i) => [n, (i + 1) * 100]);
    const out = await merge(
      one(block(eight)),
      one(block(desc(eight))),
      one(block([...eight.slice(0, 3), ['New', 5189], ...eight.slice(3), ['Last', 5203]])),
    );
    expect(out.result.conflicts).toEqual([]);
    expect(out.check?.residue).toEqual([]);
    expect((out.written?.notices ?? []).join(' ')).not.toMatch(/both added rows past the end/);
    const names = Object.values(must(out.model?.sheets[0], 'the merged sheet').cells)
      .filter((cell) => cell.c === 1 && cell.r > 1)
      .map((cell) => cell.value);
    expect(names.toSorted()).toEqual([...'ABCDEFGH'.split(''), 'Last', 'New'].toSorted());
  });
});

describe('dates are numbers in order (should 9)', () => {
  const DATES = [45292, 45323, 45352, 45383, 45413];
  /** dates in A from 1 January 2024, rates in B, D2 the day looked up, E2 its rate by approximate match */
  const book = (on: number, cached: number, rates = [0.01, 0.02, 0.03, 0.04, 0.05]) =>
    xlsx([
      {
        name: 'S',
        rows: [
          ['From', 'Rate', null, 'On', 'Rate then'],
          ...DATES.map((d, i): Cell[] => [
            { date: d },
            rates[i],
            null,
            ...(i === 0
              ? ([{ date: on }, { f: 'VLOOKUP(D2,$A$2:$B$6,2,TRUE)', v: cached }] as Cell[])
              : []),
          ]),
        ],
      },
    ]);

  it('an approximate lookup over a sorted date column is recalculated, not marked', async () => {
    // Main moves the day looked up into April; the draft changes April's rate
    const out = await merge(
      book(45323, 0.02),
      book(45393, 0.04),
      book(45323, 0.02, [0.01, 0.02, 0.03, 0.4, 0.05]),
    );
    expect(out.result.conflicts).toEqual([]);
    expect(out.written?.notRecalculated ?? []).toEqual([]);
    expect(await at(must(out.written, 'a written file').buffer, 1, 'E2')).toMatchObject({
      value: 0.4,
    });
  });
});

/** The records with a filter, a name, a rule, a validation and a chart over them. */
const filtered = (records: Rec[]) => {
  const end = records.length + 1;
  return one(
    block(records),
    `<autoFilter ref="A1:B${end}"/>${tail(end)}`,
    { Amounts: `S!$B$2:$B$${end}` },
    `S!$B$2:$B$${end}`,
  );
};

describe('a sort alone, filters, and pivot tables over moved records (the nineteenth review)', () => {
  it('a sort alone changes no name, rule, validation, filter or chart range (should 1)', async () => {
    const [b, d] = await Promise.all(
      [filtered(PEOPLE), filtered(desc(PEOPLE))].map((file) => xlsxEngine.parse(file)),
    );
    const diff = xlsxEngine.diff(b, d);
    expect(diff.counts.items).toBe(0);
    // the chart's drawing is named: whether Excel moves a picture with the records it sorts
    // depends on how the picture is anchored (a follow-up)
    expect(diff.alsoDifferent?.filter((place) => !place.startsWith('the drawing'))).toEqual([]);
  });

  it.each([
    ['Main deletes the first record; the draft sorts', PEOPLE.slice(1), desc(PEOPLE)],
    [
      'Main deletes the first record; the draft moves it to the end',
      PEOPLE.slice(1),
      [...PEOPLE.slice(1), PEOPLE[0]],
    ],
    ['Main deletes the last record; the draft sorts', PEOPLE.slice(0, 3), desc(PEOPLE)],
  ])(
    '%s: the filter covers the records left, and the self-check holds filters (minor 3)',
    async (_what, main, draft) => {
      const out = await merge(filtered(PEOPLE), filtered(main), filtered(draft));
      expect(out.result.conflicts).toEqual([]);
      const buffer = must(out.written, 'a written file').buffer;
      expect(
        /<autoFilter ref="([^"]+)"/.exec(await part(buffer, 'xl/worksheets/sheet1.xml'))?.[1],
      ).toBe('A1:B4');
      expect(out.check?.residue).toEqual([]);
      expect(out.check?.notCarried ?? []).toEqual([]);
    },
  );

  it('a pivot table reading records one side shortened and the other lengthened reads the merged block', async () => {
    // the pivot table's output below the records, so row edits beside them are not inside it
    const built = await JSZip.loadAsync(pivotBook());
    const table = await must(built.file('xl/pivotTables/pivotTable1.xml'), 'the pivot table').async(
      'string',
    );
    built.file(
      'xl/pivotTables/pivotTable1.xml',
      table.replace(/<location ref="[^"]+"/, '<location ref="F20:G23"'),
    );
    const base = await built.generateAsync({ type: 'nodebuffer' });
    const main = (await applyEditsDetailed(base, [{ kind: 'deleteRow', sheet: 'S1', row: 4 }]))
      .buffer;
    const draft = (
      await applyEditsDetailed(base, [
        { kind: 'insertRow', sheet: 'S1', row: 3 },
        { kind: 'set', sheet: 'S1', addr: 'A3', input: 'East' },
        { kind: 'set', sheet: 'S1', addr: 'B3', input: 'Pads' },
        { kind: 'set', sheet: 'S1', addr: 'C3', input: '5' },
      ])
    ).buffer;
    const out = await merge(base, main, draft);
    expect(out.result.conflicts).toEqual([]);
    const buffer = must(out.written, 'a written file').buffer;
    expect(out.written?.lost).toBeUndefined();
    expect(
      /<worksheetSource ref="([^"]+)"/.exec(
        await part(buffer, 'xl/pivotCache/pivotCacheDefinition1.xml'),
      )?.[1],
    ).toBe('A1:C4');
    expect(
      /<location ref="([^"]+)"/.exec(await part(buffer, 'xl/pivotTables/pivotTable1.xml'))?.[1],
    ).toBe('F20:G23');
    expect(out.check?.residue).toEqual([]);
  });
});
