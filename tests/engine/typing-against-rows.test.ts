/**
 * The property behind "below the data" (review 7, round five), over every
 * real workbook: when one side only types into cells (just below the data,
 * a few rows below, far below; on up to three sheets) and the other only
 * inserts or deletes a row (inside the data or below it), the merge has no
 * conflict; every address the cells do not hold (data validations,
 * conditional formats, merged ranges, defined names) is where the row change
 * alone put it; and each typed cell moves with its row when the row change
 * moved cells (it was inside the data), and keeps its row otherwise. Few of
 * the workbooks hold anything below their data, so each gets, on its first
 * sheet and in memory only, a validation two rows below the data, a
 * conditional format four below, a merged range five below and a name six
 * below: a row deleted three below the data falls between them.
 */
import { readdirSync, readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { toA1 } from '../../src/engine/xlsx/a1';
import type { CellEdit } from '../../src/engine/xlsx/edits';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { isKind } from '../../src/engine/common/file-kinds';

const DIR = 'tests/fixtures/real/xlsx';
const FILES = readdirSync(DIR)
  .filter((name) => isKind(name, 'xlsx'))
  .toSorted();

/** The addresses a file holds outside its cells: per part, sorted. */
async function addresses(file: Buffer): Promise<string[]> {
  const zip = await JSZip.loadAsync(file);
  const out: string[] = [];
  for (const path of Object.keys(zip.files).toSorted()) {
    if (!/^xl\/(worksheets\/sheet\d+|workbook)\.xml$/.test(path)) continue;
    const xml = (await zip.file(path)?.async('string')) ?? '';
    const found = [
      ...[...xml.matchAll(/\ssqref="([^"]*)"/g)].map((match) => `sqref ${match[1]}`),
      ...[...xml.matchAll(/<mergeCell ref="([^"]*)"/g)].map((match) => `merge ${match[1]}`),
      ...[...xml.matchAll(/<definedName [^>]*>([^<]*)</g)].map(
        (match) => `name ${match[1].replaceAll("'", '')}`,
      ),
    ];
    out.push(...found.toSorted().map((address) => `${path}: ${address}`));
  }
  return out;
}

/** Elements that come after each added one in a worksheet, in the schema's order. */
const AFTER = {
  mergeCells: ['phoneticPr', 'conditionalFormatting', 'dataValidations'],
  conditionalFormatting: ['dataValidations'],
  dataValidations: [],
};
const TAIL = [
  'hyperlinks',
  'printOptions',
  'pageMargins',
  'pageSetup',
  'headerFooter',
  'rowBreaks',
  'colBreaks',
  'customProperties',
  'cellWatches',
  'ignoredErrors',
  'smartTags',
  'drawing',
  'legacyDrawing',
  'legacyDrawingHF',
  'picture',
  'oleObjects',
  'controls',
  'webPublishItems',
  'tableParts',
  'extLst',
];

/** `xml` with `element` added where the schema puts it (into the existing list when there is one). */
function addTo(xml: string, list: keyof typeof AFTER, item: string): string {
  if (list !== 'conditionalFormatting' && xml.includes(`</${list}>`))
    return xml
      .replace(`</${list}>`, `${item}</${list}>`)
      .replace(new RegExp(`<${list} count="\\d+"`), `<${list}`);
  const element = list === 'conditionalFormatting' ? item : `<${list}>${item}</${list}>`;
  // only top-level elements count: a conditional format's rule has an extLst of its own
  const from = Math.max(
    xml.indexOf('</sheetData>'),
    list === 'mergeCells' ? -1 : xml.lastIndexOf('</conditionalFormatting>'),
  );
  const at = [...AFTER[list], ...TAIL]
    .map((name) => {
      const found = xml.slice(from).search(new RegExp(`<${name}[\\s/>]`));
      return found < 0 ? -1 : from + found;
    })
    .filter((index) => index >= 0);
  const index = at.length ? Math.min(...at) : xml.lastIndexOf('</worksheet>');
  return xml.slice(0, index) + element + xml.slice(index);
}

/** The workbook with things below the data of its first sheet, or itself when its parts are not plain. */
async function withItemsBelow(file: Buffer, sheet: string, end: number): Promise<Buffer> {
  const zip = await JSZip.loadAsync(file);
  const workbook = (await zip.file('xl/workbook.xml')?.async('string')) ?? '';
  const rels = (await zip.file('xl/_rels/workbook.xml.rels')?.async('string')) ?? '';
  const id = /<sheet [^>]*r:id="([^"]+)"/.exec(workbook)?.[1];
  const target =
    id && new RegExp(`<Relationship [^>]*Id="${id}"[^>]*Target="([^"]+)"`).exec(rels)?.[1];
  const target2 =
    id && new RegExp(`<Relationship [^>]*Target="([^"]+)"[^>]*Id="${id}"`).exec(rels)?.[1];
  const part = (target || target2 || '').replace(/^\/?(xl\/)?/, 'xl/');
  let xml = (await zip.file(part)?.async('string')) ?? '';
  if (!xml.includes('<worksheet') || !workbook.includes('<workbook')) return file;
  xml = addTo(xml, 'mergeCells', `<mergeCell ref="A${end + 5}:B${end + 5}"/>`);
  xml = addTo(
    xml,
    'conditionalFormatting',
    `<conditionalFormatting sqref="A${end + 4}"><cfRule type="cellIs" priority="99" operator="greaterThan"><formula>5</formula></cfRule></conditionalFormatting>`,
  );
  xml = addTo(
    xml,
    'dataValidations',
    `<dataValidation type="whole" operator="greaterThan" sqref="A${end + 2}"><formula1>0</formula1></dataValidation>`,
  );
  const name = `<definedName name="BelowTheData">'${sheet.replaceAll("'", "''")}'!$A${end + 6}</definedName>`;
  const names = workbook.includes('</definedNames>')
    ? workbook.replace('</definedNames>', `${name}</definedNames>`)
    : workbook.replace('</sheets>', `</sheets><definedNames>${name}</definedNames>`);
  zip.file(part, xml);
  zip.file('xl/workbook.xml', names);
  return zip.generateAsync({ type: 'nodebuffer' });
}

describe('one side types, the other inserts or deletes a row', () => {
  it(
    'over every real workbook: no conflict, addresses where the row change put them, typed cells with their rows',
    {
      timeout: 900_000,
    },
    async () => {
      const problems: string[] = [];
      let merges = 0;
      let added = 0;
      for (const name of FILES) {
        const original = readFileSync(`${DIR}/${name}`);
        const read = await parseXlsx(original).catch(() => null);
        if (!read?.sheets.length) continue;
        const first = read.sheets[0];
        const firstEnd = Math.max(0, ...Object.values(first.cells).map((cell) => cell.r));
        const base = await withItemsBelow(original, first.name, firstEnd);
        const model = await parseXlsx(base).catch(() => null);
        if (!model) {
          problems.push(`${name}: cannot be read with the things added below its data`);
          continue;
        }
        if (base !== original) added++;
        const lastRow = (sheet: (typeof model.sheets)[number]): number =>
          Math.max(0, ...Object.values(sheet.cells).map((cell) => cell.r));
        const lastCol = (sheet: (typeof model.sheets)[number]): number =>
          Math.max(0, ...Object.values(sheet.cells).map((cell) => cell.c));
        // typed: just below, 7 below and 300 below the data, on up to three sheets
        const typed: Array<{ sheet: string; r: number; c: number; value: number }> = [];
        model.sheets.slice(0, 3).forEach((sheet, s) => {
          [1, 7, 300].forEach((below, k) =>
            typed.push({
              sheet: sheet.name,
              r: lastRow(sheet) + below,
              c: Math.max(1, lastCol(sheet)) + k,
              value: 900_000 + s * 10 + k,
            }),
          );
        });
        const typing: CellEdit[] = typed.map((cell) => ({
          kind: 'set',
          sheet: cell.sheet,
          addr: toA1(cell.r, cell.c),
          input: String(cell.value),
        }));
        const target = model.sheets[0];
        const end = lastRow(target);
        for (const kind of ['insertRow', 'deleteRow'] as const)
          for (const row of [2, end + 3])
            for (const typer of ['main', 'draft'] as const) {
              const label = `${name} ${kind} ${row} (typed on ${typer})`;
              try {
                const change: CellEdit[] = [{ kind, sheet: target.name, row }];
                const changed = (await applyEditsDetailed(base, change)).buffer;
                const typedFile = (await applyEditsDetailed(base, typing)).buffer;
                const [main, draft] =
                  typer === 'main' ? [typedFile, changed] : [changed, typedFile];
                const result = xlsxEngine.merge(
                  model,
                  await parseXlsx(main),
                  await parseXlsx(draft),
                  {},
                );
                merges++;
                if (result.unresolved.length) {
                  problems.push(
                    `${label}: ${result.unresolved.map((c) => c.description).join(' ')}`,
                  );
                  continue;
                }
                const out = await result.write({ base, main, branch: draft });
                const merged = await parseXlsx(out.buffer);
                if (!result.selfCheck(merged).ok) problems.push(`${label}: self-check`);
                const [want, got] = await Promise.all([addresses(changed), addresses(out.buffer)]);
                if (want.join('\n') !== got.join('\n'))
                  problems.push(
                    `${label}: addresses ${got
                      .filter((a) => !want.includes(a))
                      .slice(0, 3)
                      .join(', ')} where the row change has ${want
                      .filter((a) => !got.includes(a))
                      .slice(0, 3)
                      .join(', ')}`,
                  );
                const shift = kind === 'insertRow' ? 1 : -1;
                for (const cell of typed) {
                  // the row change moved cells only when it was inside the data
                  const moves = cell.sheet === target.name && row <= end && cell.r >= row;
                  const r = moves ? cell.r + shift : cell.r;
                  const sheet = merged.sheets.find((candidate) => candidate.name === cell.sheet);
                  const found = sheet?.cells[`${r}:${cell.c}`]?.value;
                  if (found !== cell.value)
                    problems.push(
                      `${label}: ${cell.value} not at ${cell.sheet}!${toA1(r, cell.c)}`,
                    );
                }
              } catch (error) {
                problems.push(`${label}: ${(error as Error).message.slice(0, 160)}`);
              }
            }
      }
      expect(merges).toBeGreaterThan(100);
      expect(added).toBeGreaterThan(10);
      expect(problems).toEqual([]);
    },
  );
});
