/**
 * `--key Sheet!Column` on diff and merge (the twenty-third review): the
 * column a sheet's rows are matched by, as the server passes the keys a
 * person chose. A column that cannot key the rows is named, not refused; a
 * malformed one is a usage error.
 */
import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';
import { makeFileCommands, runCli } from '../../src/cli/main';
import { parseXlsx } from '../../src/engine';
import { captured, put, scratchFolder } from './files';

const folder = scratchFolder();

async function cli(argv: string[]): Promise<{ code: number; out: string; err: string }> {
  const io = captured(folder);
  const code = await runCli(argv, makeFileCommands(io), io);
  return { code, ...io.text() };
}

type Row = Array<string | number>;

async function book(rows: Row[], sheetName = 'Ledger'): Promise<Buffer> {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet(sheetName);
  for (const row of rows) sheet.addRow(row);
  return Buffer.from(await workbook.xlsx.writeBuffer());
}

const HEAD: Row = ['ID', 'Name', 'Region', 'Amount'];
const BASE: Row[] = [
  HEAD,
  [101, 'Ash', 'North', 10],
  [205, 'Birch', 'South', 20],
  [312, 'Cedar', 'East', 30],
  [418, 'Dogwood', 'West', 40],
];

describe('--key', () => {
  it('diff --key names how the rows were matched in --json, and a column that cannot key them', async () => {
    const before = put(folder, 'before.xlsx', await book(BASE));
    const after = put(
      folder,
      'after.xlsx',
      await book([HEAD, BASE[4], BASE[2], BASE[3], [101, 'Ivy', 'Lowlands', 11]]),
    );
    const keyed = await cli(['diff', before, after, '--json', '--key', 'ledger!A']);
    expect(keyed.code).toBe(1);
    const matching = JSON.parse(keyed.out).diff.sheets[0].rowMatching;
    expect(matching.key).toEqual({ column: 1, header: 'ID', named: true });
    const quoted = await cli(['diff', before, after, '--json', '--key', "'Ledger'!3"]);
    expect(JSON.parse(quoted.out).diff.sheets[0].rowMatching.keyNotUsed).toBeNull();
    const absent = await cli(['diff', before, after, '--json', '--key', 'Ledger!Q']);
    expect(JSON.parse(absent.out).diff.sheets[0].rowMatching.keyNotUsed).toMatchObject({
      column: 17,
      why: 'missing',
    });
  });

  it('merge --key: the draft’s edit lands on its record when Main sorted', async () => {
    const files = {
      base: put(folder, 'm-base.xlsx', await book(BASE)),
      main: put(folder, 'm-main.xlsx', await book([HEAD, BASE[4], BASE[3], BASE[2], BASE[1]])),
      draft: put(
        folder,
        'm-draft.xlsx',
        await book(BASE.map((row) => (row[0] === 205 ? [205, 'Birch', 'South', 25] : row))),
      ),
    };
    const out = `${folder}/m-out.xlsx`;
    const merged = await cli([
      'merge',
      files.base,
      files.main,
      files.draft,
      '--out',
      out,
      '--key',
      'Ledger!A',
    ]);
    expect(merged.code).toBe(0);
    const { readFileSync } = await import('node:fs');
    const sheet = (await parseXlsx(readFileSync(out))).sheets[0];
    const birch = [2, 3, 4, 5].find((r) => sheet.cells[`${r}:1`]?.value === 205) as number;
    expect(sheet.cells[`${birch}:4`]?.value).toBe(25);
  });

  it('refuses a key it cannot read, or two for one sheet, with exit code 2', async () => {
    const before = put(folder, 'r-before.xlsx', await book(BASE));
    for (const key of ['A', 'Ledger!', 'Ledger!1A', '!B', 'Ledger!0']) {
      const refused = await cli(['diff', before, before, '--key', key]);
      expect(refused.code, key).toBe(2);
      expect(refused.err).toContain('--key takes a sheet and a column');
    }
    const twice = await cli(['diff', before, before, '--key', 'Ledger!A', '--key', 'ledger!B']);
    expect(twice.code).toBe(2);
    expect(twice.err).toContain('twice');
  });
});
