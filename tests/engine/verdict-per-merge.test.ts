/**
 * A merge's verdict on the file it wrote is its own (the fifteenth server
 * look, MUST 1). Two merges of different inputs can write the same bytes: A,
 * whose draft changed the title Main also changed, cannot carry it (Main's is
 * kept, named, and "Nothing is lost in writing" fails); B, whose draft left
 * the title alone, writes the same file and has nothing to name. B's answer
 * must not depend on whether A ran first in the same process, as it did when
 * the verdict was kept by the written bytes alone.
 */
import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';
import { xlsxChecks } from '../../src/engine/checks/xlsx-checks';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { must } from '../helpers';

const nothingLost = must(
  xlsxChecks.find((check) => check.key === 'xlsx.nothing-lost'),
  'the nothing-lost check',
);

const at = (second: number) => new Date(Date.UTC(2026, 11, 15, 18, 28, second));

async function rentBook(title: string, rent: number, created: Date): Promise<Buffer> {
  const workbook = new ExcelJS.Workbook();
  workbook.created = workbook.modified = created;
  workbook.title = title;
  const sheet = workbook.addWorksheet('Rent');
  sheet.getCell('A1').value = 'Base rent';
  sheet.getCell('B1').value = rent;
  sheet.getCell('B2').value = { formula: 'B1*2', result: rent * 2 };
  return Buffer.from(await workbook.xlsx.writeBuffer());
}

interface Answer {
  bytes: string;
  unmerged: string[];
  check: string;
  selfCheckOk: boolean;
}

/** Merge `draft` into Main, write it, read it back, and check it as the server does. */
async function mergeOf(base: Buffer, main: Buffer, draft: Buffer): Promise<Answer> {
  const [b, m, d] = await Promise.all([base, main, draft].map((file) => xlsxEngine.parse(file)));
  const result = xlsxEngine.merge(b, m, d, {});
  expect(result.unresolved).toEqual([]);
  const written = await result.write({ base, main, branch: draft });
  const head = await xlsxEngine.parse(written.buffer);
  const selfCheck = result.selfCheck(head);
  const check = nothingLost.run({ kind: 'xlsx', base: m, head, diff: xlsxEngine.diff(m, head) });
  return {
    bytes: written.buffer.toString('base64'),
    unmerged: head.unmerged ?? [],
    check: check.status,
    selfCheckOk: selfCheck.ok,
  };
}

describe('a merge’s verdict on the file it wrote', () => {
  it('is its own: a merge writing the same bytes as one that failed gets the same answer in either order', async () => {
    const base = await rentBook('Rent', 1000, at(11));
    const main = await rentBook('Rent (Main)', 1000, at(12));
    const draftA = await rentBook('Rent (draft)', 1100, at(17));
    const draftB = await rentBook('Rent', 1100, at(17));

    const aThenB = [await mergeOf(base, main, draftA), await mergeOf(base, main, draftB)];
    const bThenA = [await mergeOf(base, main, draftB), await mergeOf(base, main, draftA)];
    const [a1, b1] = aThenB;
    const [b2, a2] = bThenA;

    // the case is the one at issue: both merges write the very same file
    expect(a1.bytes).toBe(b1.bytes);
    // A could not carry its title, and says so
    expect(a1.unmerged.join(' ')).toContain('docProps/core.xml');
    expect(a1.check).toBe('failed');
    // B had nothing to carry there: nothing named, whatever ran before it
    expect(b1).toEqual({ ...b2, bytes: b1.bytes });
    expect(b1.unmerged).toEqual([]);
    expect(b1.check).not.toBe('failed');
    // and A's answer does not depend on the order either
    expect(a2).toEqual({ ...a1, bytes: a2.bytes });
  });

  it('is not found on a file the merge did not write', async () => {
    const base = await rentBook('Rent', 1000, at(11));
    const main = await rentBook('Rent (Main)', 1000, at(12));
    const draft = await rentBook('Rent (draft)', 1100, at(17));
    const [b, m, d] = await Promise.all([base, main, draft].map((file) => xlsxEngine.parse(file)));
    const result = xlsxEngine.merge(b, m, d, {});
    await result.write({ base, main, branch: draft });
    // Main's file, read back, is not the merge's output: no verdict of the merge's is set on it
    const other = await xlsxEngine.parse(main);
    result.selfCheck(other);
    expect(other.unmerged).toBeUndefined();
  });
});
