/**
 * A formula the engine holds at Excel's stored value (a link to another
 * workbook's cell, a reference to its own cell) changes only by its value: a
 * side that refreshed or re-pointed the link changed it. The merge took
 * Main's stored value whenever the formula's text was unchanged, so the
 * draft's refreshed link was written back at Main's old value under the
 * draft's link part, unmarked (the twenty-first review, must 2).
 */
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { workbookParts, worksheet } from './builders/packages';
import { buildZip, type RawEntry } from './builders/zip';

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const RELS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006/relationships';

/** S1: A1 a number, B1 `formula` stored as `held`, C1 `c1`, D1 =B1*2; with a link to `target`, cached `held`. */
function book(formula: string, held: number, c1: number, target = 'budget.xlsx'): Buffer {
  return withLink(
    `<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>${formula.replace(/'/g, '&apos;')}</f><v>${held}</v></c>` +
      `<c r="C1"><v>${c1}</v></c><c r="D1"><f>B1*2</f><v>${held * 2}</v></c></row></sheetData>`,
    [held],
    target,
  );
}

/** One sheet of `sheetData`, with a link to `target` whose Sheet1!A1, A2, … are cached as `cache`. */
function withLink(sheetData: string, cache: number[], target = 'budget.xlsx'): Buffer {
  const sheet = worksheet(sheetData);
  const parts = workbookParts(
    [sheet],
    '<externalReferences><externalReference r:id="rIdX"/></externalReferences>',
  );
  return buildZip(
    parts
      .map((entry): RawEntry => {
        if (entry.name === 'xl/_rels/workbook.xml.rels')
          return {
            ...entry,
            content: String(entry.content).replace(
              '</Relationships>',
              `<Relationship Id="rIdX" Type="${RELS}/externalLink" Target="externalLinks/externalLink1.xml"/></Relationships>`,
            ),
          };
        if (entry.name === '[Content_Types].xml')
          return {
            ...entry,
            content: String(entry.content).replace(
              '</Types>',
              '<Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/></Types>',
            ),
          };
        return entry;
      })
      .concat([
        {
          name: 'xl/externalLinks/externalLink1.xml',
          content: `${XML}<externalLink xmlns="${MAIN}" xmlns:r="${RELS}"><externalBook r:id="rId1"><sheetNames><sheetName val="Sheet1"/></sheetNames><sheetDataSet><sheetData sheetId="0">${cache.map((v, k) => `<row r="${k + 1}"><cell r="A${k + 1}"><v>${v}</v></cell></row>`).join('')}</sheetData></sheetDataSet></externalBook></externalLink>`,
        },
        {
          name: 'xl/externalLinks/_rels/externalLink1.xml.rels',
          content: `${XML}<Relationships xmlns="${PACKAGE}"><Relationship Id="rId1" Type="${RELS}/externalLinkPath" Target="${target}" TargetMode="External"/></Relationships>`,
        },
      ]),
  );
}

async function merged(base: Buffer, main: Buffer, draft: Buffer, resolutions = {}) {
  const [b, m, d] = await Promise.all([base, main, draft].map((file) => xlsxEngine.parse(file)));
  const result = xlsxEngine.merge(b, m, d, resolutions);
  if (result.unresolved.length) return { conflicts: result.conflicts };
  const written = await result.write({ base, main, branch: draft });
  const back = await xlsxEngine.parse(written.buffer);
  return {
    conflicts: result.conflicts,
    b1: back.sheets[0].cells['1:2']?.value,
    d1: back.sheets[0].cells['1:4']?.value,
    stale: written.notRecalculated ?? [],
    ok: result.selfCheck(back).ok,
  };
}

const LINK = "'[1]Sheet1'!A1";

describe('a value held as Excel stored it is what a side changes', () => {
  it.each([
    ['refreshes the link', 'budget.xlsx'],
    ['re-points the link', 'budget_2024.xlsx'],
  ])(
    // what reads it is computed from the draft's value, and only the link is marked (the
    // twenty-second review, minor 1: D1 kept Main's 20, marked)
    'the draft %s, Main edits elsewhere: the draft’s value, and what reads it computed from it',
    async (_what, target) => {
      const out = await merged(book(LINK, 10, 1), book(LINK, 10, 2), book(LINK, 20, 1, target));
      expect(out.conflicts).toEqual([]);
      expect(out.b1).toBe(20);
      expect(out.d1).toBe(40);
      expect(out.stale).toEqual(["'S1'!B1"]);
      expect(out.ok).toBe(true);
    },
  );

  it('Main refreshes the link, the draft edits elsewhere: Main’s value', async () => {
    const out = await merged(book(LINK, 10, 1), book(LINK, 20, 1), book(LINK, 10, 2));
    expect(out.b1).toBe(20);
    expect(out.d1).toBe(40);
    expect(out.ok).toBe(true);
  });

  it('both refresh it to different values: asked, and each answer writes its value', async () => {
    const files = [book(LINK, 10, 1), book(LINK, 20, 1), book(LINK, 30, 1)] as const;
    const asked = await merged(...files);
    expect(asked.conflicts).toHaveLength(1);
    const [conflict] = asked.conflicts;
    for (const [key, value] of [
      ['main', 20],
      ['branch', 30],
    ] as const) {
      const out = await merged(...files, { [conflict.id]: key });
      expect(out.b1).toBe(value);
      expect(out.ok).toBe(true);
    }
  });

  it('a reference to its own cell, its stored value changed by the draft: the draft’s value', async () => {
    const out = await merged(book('S1!B1', 10, 1), book('S1!B1', 10, 2), book('S1!B1', 20, 1));
    expect(out.b1).toBe(20);
    expect(out.ok).toBe(true);
  });
});

/** Names in A, a link to Sheet1!A(n) in B for each, cached as `values`, and their total under them. */
function records(order: number[], values: number[]): Buffer {
  const rows = order.map((n, k) => {
    const r = k + 2;
    return `<row r="${r}"><c r="A${r}" t="inlineStr"><is><t>${'abc'[n - 1]}</t></is></c><c r="B${r}"><f>&apos;[1]Sheet1&apos;!A${n}</f><v>${values[n - 1]}</v></c></row>`;
  });
  const total = values.reduce((sum, v) => sum + v, 0);
  return withLink(
    `<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>name</t></is></c></row>${rows.join('')}` +
      `<row r="5"><c r="B5"><f>SUM(B2:B4)</f><v>${total}</v></c></row></sheetData>`,
    values,
  );
}

describe('a link refreshed on a record the other side moved', () => {
  it('the draft sorts, Main refreshes: the total is Excel’s (27), or marked', async () => {
    const out = await mergedCells(
      records([1, 2, 3], [10, 7, 3]),
      records([1, 2, 3], [15, 8, 4]),
      records([3, 2, 1], [10, 7, 3]),
    );
    const total = out.cells['5:2']?.value;
    expect(total === 27 || out.stale.includes("'S1'!B5")).toBe(true);
    // every link keeps its own text: a link is never shifted onto another record's cell
    for (let r = 2; r <= 4; r++) {
      const name = String(out.cells[`${r}:1`]?.value);
      expect(out.cells[`${r}:2`]?.formula).toBe(`'[1]Sheet1'!A${'abc'.indexOf(name) + 1}`);
    }
    expect(out.ok).toBe(true);
  });
});

async function mergedCells(base: Buffer, main: Buffer, draft: Buffer) {
  const [b, m, d] = await Promise.all([base, main, draft].map((file) => xlsxEngine.parse(file)));
  const result = xlsxEngine.merge(b, m, d, {});
  expect(result.unresolved).toEqual([]);
  const written = await result.write({ base, main, branch: draft });
  const back = await xlsxEngine.parse(written.buffer);
  return {
    cells: back.sheets[0].cells,
    stale: written.notRecalculated ?? [],
    ok: result.selfCheck(back).ok,
  };
}
