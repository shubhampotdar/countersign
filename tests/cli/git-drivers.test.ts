/**
 * The Git diff and merge drivers, run the way Git runs them, without Git:
 * the command from the configuration, through `sh`, from the top of the work
 * tree, with the arguments and temporary file names Git gives.
 *
 * - A diff driver (`diff.<name>.command`) is run as `sh -c '<command> "$@"'`
 *   with seven arguments: the path; the old file (a temporary file named
 *   XXXXXX_<basename>), its hash and mode; the new file (the work-tree path),
 *   its hash and mode. A side that does not exist is /dev/null, ".", ".".
 *   Git stops at a driver that exits with anything but 0.
 * - A merge driver (`merge.<name>.driver`) has %O, %A, %B and %P replaced
 *   with the quoted names of the common ancestor's, the current branch's and
 *   the other branch's temporary files (./.merge_file_XXXXXX) and the path,
 *   and is run as `sh -c '<command>'`. It leaves the result in %A; an exit
 *   code other than 0 is a conflict.
 */
import { spawnSync } from 'node:child_process';
import { mkdirSync, readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { parseXlsx } from '../../src/engine';
import { cannotMergeYet } from '../../src/engine/common/written-faults';
import { put, real, scratchFolder, tableWorkbook, workbook } from './files';

const ROOT = join(__dirname, '../..');
/** The program as docs/git.md configures it, with this checkout's entry for the file commands. */
const PROGRAM = [
  process.execPath,
  join(ROOT, 'node_modules/tsx/dist/cli.mjs'),
  join(__dirname, 'entry.ts'),
]
  .map((part) => `'${part.replace(/'/g, `'\\''`)}'`)
  .join(' ');
const DIFF_COMMAND = `${PROGRAM} diff --git`;
const MERGE_DRIVER = `${PROGRAM} merge --git %O %A %B %P`;

const folder = scratchFolder();
const worktree = join(folder, 'work');
const temp = join(folder, 'tmp');
mkdirSync(join(worktree, 'models'), { recursive: true });
mkdirSync(temp);

/** The hash and mode Git gives for a side: "." for one that does not exist. */
const hex = (file: string): string =>
  file === '/dev/null' ? '.' : 'e69de29bb2d1d6434b8b29ae775ad8c2e48c5391';
const mode = (file: string): string => (file === '/dev/null' ? '.' : '100644');

/** What Git does for `git diff` on one path with an external diff driver. */
function gitDiff(path: string, oldFile: string, newFile: string) {
  return runDiff([
    path,
    oldFile,
    hex(oldFile),
    mode(oldFile),
    newFile,
    hex(newFile),
    mode(newFile),
  ]);
}

/** The driver run with the arguments given, as Git runs it. */
function runDiff(args: string[]) {
  return spawnSync('/bin/sh', ['-c', `${DIFF_COMMAND} "$@"`, DIFF_COMMAND, ...args], {
    cwd: worktree,
    encoding: 'utf8',
    env: { ...process.env, npm_lifecycle_event: undefined, INIT_CWD: undefined },
  });
}

const quote = (text: string) => `'${text.replace(/'/g, `'\\''`)}'`;

/** What Git does for a path whose three versions all differ, with a merge driver; `limit` caps the size of a file it writes (512-byte blocks). */
function gitMerge(path: string, base: Buffer, current: Buffer, other: Buffer, limit?: number) {
  const names = ['.merge_file_a1B2c3', '.merge_file_d4E5f6', '.merge_file_g7H8i9'];
  [base, current, other].forEach((bytes, i) => put(worktree, names[i], bytes));
  const command = MERGE_DRIVER.replace('%O', quote(`./${names[0]}`))
    .replace('%A', quote(`./${names[1]}`))
    .replace('%B', quote(`./${names[2]}`))
    .replace('%P', quote(path));
  const run = spawnSync('/bin/sh', ['-c', limit ? `ulimit -f ${limit}; ${command}` : command], {
    cwd: worktree,
    encoding: 'utf8',
    // tsx's cache would be written under the cap too
    env: {
      ...process.env,
      npm_lifecycle_event: undefined,
      INIT_CWD: undefined,
      ...(limit ? { TSX_DISABLE_CACHE: '1' } : {}),
    },
  });
  return { ...run, result: readFileSync(join(worktree, names[1])) };
}

const base = real('xlsx/xlookup.xlsx');

describe('the diff driver', () => {
  it('prints the changes in a file Git compares, and exits 0', async () => {
    put(temp, 'Xy12Ab_budget.xlsx', base);
    put(
      worktree,
      'models/budget.xlsx',
      await workbook(base, [{ kind: 'set', sheet: 'Sheet1', addr: 'B5', input: '42' }]),
    );
    const run = gitDiff(
      'models/budget.xlsx',
      join(temp, 'Xy12Ab_budget.xlsx'),
      'models/budget.xlsx',
    );
    expect(run.stderr).toBe('');
    expect(run.status).toBe(0);
    expect(run.stdout).toContain(
      'diff --countersign a/models/budget.xlsx b/models/budget.xlsx\nWorkbook: 1 cell changed',
    );
    expect(run.stdout).toContain('B5  input: 4390 → 42');
  }, 60_000);

  it('says what a file added or deleted holds', () => {
    const added = gitDiff('models/budget.xlsx', '/dev/null', 'models/budget.xlsx');
    expect(added.status).toBe(0);
    expect(added.stdout).toContain('Added: a workbook of 3 sheets and 97 cells.');
    const deleted = gitDiff('models/budget.xlsx', join(temp, 'Xy12Ab_budget.xlsx'), '/dev/null');
    expect(deleted.stdout).toContain('Deleted: a workbook of 3 sheets');
  }, 60_000);

  it('compares a renamed file, given the new path and the rename as Git adds them', () => {
    put(worktree, 'models/renamed.xlsx', base);
    const old = join(temp, 'Xy12Ab_budget.xlsx');
    const run = runDiff([
      'models/budget.xlsx',
      old,
      hex(old),
      mode(old),
      'models/renamed.xlsx',
      hex(old),
      mode(old),
      'models/renamed.xlsx',
      'similarity index 100%\nrename from models/budget.xlsx\nrename to models/renamed.xlsx\n',
    ]);
    expect(run.status).toBe(0);
    expect(run.stdout).toMatch(
      /^diff --countersign a\/models\/budget.xlsx b\/models\/renamed.xlsx\nrenamed from models\/budget.xlsx to models\/renamed.xlsx\n/,
    );
  }, 60_000);

  it('names an unmerged file, given only its path as Git gives it, and exits 0', () => {
    const run = runDiff(['models/budget.xlsx']);
    expect([run.status, run.stdout]).toEqual([0, '* Unmerged path models/budget.xlsx\n']);
  }, 60_000);

  it('names a file it cannot read in place of its changes, and exits 0 so git diff goes on', () => {
    put(worktree, 'models/broken.xlsx', base.subarray(0, 1000));
    const run = gitDiff('models/broken.xlsx', '/dev/null', 'models/broken.xlsx');
    expect(run.status).toBe(0);
    expect(run.stdout).toMatch(
      /^diff --countersign a\/models\/broken.xlsx b\/models\/broken.xlsx\n.+/,
    );
  }, 60_000);
});

describe('the merge driver', () => {
  it('leaves the merged file in %A and exits 0 when both sides merge cleanly', async () => {
    const current = await workbook(base, [
      { kind: 'set', sheet: 'Sheet1', addr: 'B6', input: '7' },
    ]);
    const other = await workbook(base, [{ kind: 'set', sheet: 'Sheet1', addr: 'B8', input: '9' }]);
    const run = gitMerge('models/budget.xlsx', base, current, other);
    expect(run.status).toBe(0);
    expect(run.stdout).toBe('');
    expect(run.stderr).toContain('Merged models/budget.xlsx: 1 change from main, 1 from the draft');
    const cells = (await parseXlsx(run.result)).sheets[0].cells;
    expect([cells['6:2']?.value, cells['8:2']?.value]).toEqual([7, 9]);
  }, 60_000);

  it('leaves %A as the current branch had it and exits 1 on a conflict, naming it', async () => {
    const current = await workbook(base, [
      { kind: 'set', sheet: 'Sheet1', addr: 'B6', input: '7' },
    ]);
    const other = await workbook(base, [{ kind: 'set', sheet: 'Sheet1', addr: 'B6', input: '8' }]);
    const run = gitMerge('models/budget.xlsx', base, current, other);
    expect(run.status).toBe(1);
    expect(run.stderr).toContain('Not merged: 1 conflict to decide in models/budget.xlsx.');
    expect(run.stderr).toContain('cell|Sheet1|6|2');
    expect(run.result.equals(current)).toBe(true);
  }, 60_000);

  it('leaves %A as it was and exits 1 when the merged file is one Excel would repair, saying what to do', async () => {
    // the other branch inserts a column inside a table a formula uses, calculated from cells by
    // address, which a column's definition cannot carry: the rebuild drops the table
    const tableBase = await tableWorkbook('base');
    const current = await tableWorkbook('main');
    const other = await tableWorkbook('base', 'calc');
    const run = gitMerge('models/table.xlsx', tableBase, current, other);
    expect(run.status).toBe(1);
    expect(run.stderr).toContain(
      'Not merged: the merged file is one Excel or Word would repair on opening.',
    );
    expect(run.stderr).toContain(
      cannotMergeYet('inserting or deleting columns inside the table “Table1” on “S1”'),
    );
    expect(run.result.equals(current)).toBe(true);
  }, 60_000);

  it('leaves %A as it was when writing it fails part way (a full disk), and exits non-zero', async () => {
    const current = await workbook(base, [
      { kind: 'set', sheet: 'Sheet1', addr: 'B6', input: '7' },
    ]);
    const other = await workbook(base, [{ kind: 'set', sheet: 'Sheet1', addr: 'B8', input: '9' }]);
    // a file-size cap below the merged file's size stands in for the disk filling up
    const run = gitMerge('models/budget.xlsx', base, current, other, 8);
    expect(run.status).not.toBe(0);
    expect(run.stderr).toContain('cannot be written');
    expect(run.result.equals(current)).toBe(true);
    // and leaves nothing behind
    expect(readdirSync(worktree).filter((name) => name.includes('countersign-partial'))).toEqual(
      [],
    );
  }, 60_000);
});
