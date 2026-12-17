/**
 * Threaded comments move with their rows as cells do (the nineteenth review,
 * should 2). A row inserted or deleted moves each comment's cell; the
 * comparison reads a side's comments in the other's layout before it calls
 * the part different, and the merge does the same before it calls a side's
 * part a change. Before, the part was compared as it was written, so a plain
 * row insert read as a change to the comments, a merge of an insert against
 * a delete kept one side's part and named the other's lost, and the
 * self-check called the merged part neither side's: the command line refused
 * the file (841a1d6c, threadedComment1.xml).
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { must } from '../../src/engine/common/must';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { oneSheet } from './builders/packages';
import { buildZip } from './builders/zip';

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const THREADED_TYPE = 'http://schemas.microsoft.com/office/2017/10/relationships/threadedComment';

const text = (at: string, value: string) =>
  `<c r="${at}" t="inlineStr"><is><t>${value}</t></is></c>`;

/** A threaded comment on `ref`, its id ending in `id`. */
const comment = (ref: string, id: number) =>
  `<threadedComment ref="${ref}" dT="2026-01-01T00:00:00.00" personId="{00000000-0000-0000-0000-000000000001}" id="{00000000-0000-0000-0000-00000000000${id}}"><text>About ${ref}</text></threadedComment>`;

/**
 * Sheet S1 with "row 1" to "row 30" in A1:A30 (or in `order`, as a sort leaves
 * them) and threaded comments on "row 5", "row 20" and "row 25", wherever they are.
 */
function book(order: readonly number[] = Array.from({ length: 30 }, (_, i) => i + 1)): Buffer {
  const rows = order
    .map((value, i) => `<row r="${i + 1}">${text(`A${i + 1}`, `row ${value}`)}</row>`)
    .join('');
  const on = (value: number) => `A${order.indexOf(value) + 1}`;
  const entries = oneSheet(`<sheetData>${rows}</sheetData>`);
  const types = must(
    entries.find((entry) => entry.name === '[Content_Types].xml'),
    'the content types',
  );
  types.content = String(types.content).replace(
    '</Types>',
    '<Override PartName="/xl/threadedComments/threadedComment1.xml" ContentType="application/vnd.ms-excel.threadedcomments+xml"/></Types>',
  );
  return buildZip([
    ...entries,
    {
      name: 'xl/worksheets/_rels/sheet1.xml.rels',
      content: `${XML}<Relationships xmlns="${PR}"><Relationship Id="rT" Type="${THREADED_TYPE}" Target="../threadedComments/threadedComment1.xml"/></Relationships>`,
    },
    {
      name: 'xl/threadedComments/threadedComment1.xml',
      content: `${XML}<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">${comment(on(5), 1)}${comment(on(20), 2)}${comment(on(25), 3)}</ThreadedComments>`,
    },
  ]);
}

const refsOf = async (buffer: Buffer) =>
  [
    ...(
      await must(
        (await JSZip.loadAsync(buffer)).file('xl/threadedComments/threadedComment1.xml'),
        'the threaded comments',
      ).async('string')
    ).matchAll(/<threadedComment ref="([^"]+)"/g),
  ].map((m) => m[1]);

describe('threaded comments moved with their rows (the nineteenth review, should 2)', () => {
  it('a row inserted moves them, and the comparison does not call the part different', async () => {
    const base = book();
    const main = (await applyEditsDetailed(base, [{ kind: 'insertRow', sheet: 'S1', row: 12 }]))
      .buffer;
    expect(await refsOf(main)).toEqual(['A5', 'A21', 'A26']);
    const [b, m] = await Promise.all([base, main].map((file) => xlsxEngine.parse(file)));
    const different = xlsxEngine.diff(b, m).alsoDifferent ?? [];
    expect(different.filter((place) => place.includes('comment'))).toEqual([]);
  });

  it('an insert on one side and a delete on the other merge with both moves, nothing lost or named', async () => {
    const base = book();
    const main = (await applyEditsDetailed(base, [{ kind: 'insertRow', sheet: 'S1', row: 12 }]))
      .buffer;
    const draft = (await applyEditsDetailed(base, [{ kind: 'deleteRow', sheet: 'S1', row: 18 }]))
      .buffer;
    const [b, m, d] = await Promise.all([base, main, draft].map((file) => xlsxEngine.parse(file)));
    const result = xlsxEngine.merge(b, m, d, {});
    expect(result.conflicts).toEqual([]);
    const written = await result.write({ base, main, branch: draft });
    expect(written.lost).toBeUndefined();
    expect(await refsOf(written.buffer)).toEqual(['A5', 'A20', 'A25']);
    const check = result.selfCheck(await xlsxEngine.parse(written.buffer));
    expect(check.residue).toEqual([]);
    expect(check.notCarried ?? []).toEqual([]);
  });

  // the twentieth review, not reached: a sort on one side, an insert on the other
  it('a sort on one side and an insert on the other: each comment stays on its record', async () => {
    const base = book();
    const main = (await applyEditsDetailed(base, [{ kind: 'insertRow', sheet: 'S1', row: 12 }]))
      .buffer;
    const draft = book(Array.from({ length: 30 }, (_, i) => 30 - i));
    const [b, m, d] = await Promise.all([base, main, draft].map((file) => xlsxEngine.parse(file)));
    const result = xlsxEngine.merge(b, m, d, {});
    expect(result.conflicts).toEqual([]);
    const written = await result.write({ base, main, branch: draft });
    expect(written.lost).toBeUndefined();
    const merged = await xlsxEngine.parse(written.buffer);
    const sheet = must(merged.sheets[0], 'the sheet');
    const valueAt = (ref: string) => {
      const row = Number(ref.slice(1));
      return Object.values(sheet.cells).find((cell) => cell.r === row && cell.c === 1)?.value;
    };
    expect((await refsOf(written.buffer)).map(valueAt)).toEqual(['row 5', 'row 20', 'row 25']);
    const check = result.selfCheck(merged);
    expect(check.residue).toEqual([]);
    expect(check.notCarried ?? []).toEqual([]);
  });
});
