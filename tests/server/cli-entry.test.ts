/**
 * `countersign`, the program (src/cli/bin.ts): the file commands and the
 * operator commands in one list, the server loaded only for an operator
 * command, so `diff` runs from a checkout with no data folder and no database.
 */
import { spawnSync } from 'node:child_process';
import { existsSync, mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { afterAll, describe, expect, it } from 'vitest';
import { serverCommands } from '../../src/server/cli';
import { SERVER_COMMAND_SUMMARIES } from '../../src/server/cli-summaries';

const root = path.resolve(import.meta.dirname, '../..');
const scratch = mkdtempSync(path.join(tmpdir(), 'countersign-bin-'));
const data = path.join(scratch, 'data');

afterAll(() => rmSync(scratch, { recursive: true, force: true }));

function countersign(...args: string[]) {
  const run = spawnSync(
    process.execPath,
    ['--import', 'tsx', path.join(root, 'src/cli/bin.ts'), ...args],
    {
      cwd: root,
      encoding: 'utf8',
      env: { ...process.env, COUNTERSIGN_DATA: data, NODE_OPTIONS: '' },
    },
  );
  return { code: run.status, out: run.stdout, err: run.stderr };
}

describe('countersign', () => {
  it('lists the file commands and the operator commands', () => {
    const { code, out } = countersign('--help');
    expect(code).toBe(0);
    for (const name of ['diff', 'merge', 'stamp', 'verify-evidence', 'serve', 'backup', 'user'])
      expect(out, name).toMatch(new RegExp(`\\b${name}\\b`));
  });

  it('compares two files without a data folder or the database', () => {
    const { code, out, err } = countersign(
      'diff',
      'examples/Harbor Way Model - as sent.xlsx',
      'examples/Harbor Way Model - edited.xlsx',
    );
    expect(code, err).toBe(1);
    expect(out).toMatch(/Assumptions/);
    expect(err).not.toMatch(/SQLite/);
    expect(existsSync(data)).toBe(false);
  });

  it('says each operator command as the server does', () => {
    expect(
      Object.fromEntries(Object.entries(serverCommands).map(([k, c]) => [k, c.summary])),
    ).toEqual(SERVER_COMMAND_SUMMARIES);
  });
});
