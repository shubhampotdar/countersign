/**
 * examples/ holds the files a presenter downloads, edits and uploads in the demo, stamped with
 * versions of the seeded database. They are only right while they are exactly what the seed writes:
 * otherwise a returned copy's stamp names bytes the demo never stored, and the server treats it as
 * someone else's file. Any change that alters the bytes the seed or the engine writes fails here,
 * and the message says how to write them again.
 */
import { execFile } from 'node:child_process';
import { mkdtempSync, readdirSync, readFileSync, rmSync } from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { promisify } from 'node:util';
import { afterAll, describe, expect, it } from 'vitest';

const ROOT = path.resolve(import.meta.dirname, '../..');
const EXAMPLES = path.join(ROOT, 'examples');
const REGENERATE = 'npm run examples';
const out = mkdtempSync(path.join(os.tmpdir(), 'countersign-examples-test-'));

afterAll(() => rmSync(out, { recursive: true, force: true }));

/** The sample files in a folder: everything but its README. */
const samples = (dir: string): string[] =>
  readdirSync(dir)
    .filter((name) => name !== 'README.md' && !name.startsWith('.'))
    .toSorted();

describe('examples/', () => {
  it('is exactly what the seed writes now', async () => {
    // no COUNTERSIGN_ setting reaches the seed: it chooses its own temporary data folder
    const env = Object.fromEntries(
      Object.entries(process.env).filter(([name]) => !name.startsWith('COUNTERSIGN_')),
    );
    await promisify(execFile)(
      process.execPath,
      [
        '--disable-warning=ExperimentalWarning',
        '--import',
        'tsx',
        'scripts/seed.ts',
        '--examples',
        `--examples-dir=${out}`,
      ],
      { cwd: ROOT, env },
    );
    const written = samples(out);
    expect(written.length).toBeGreaterThan(0);
    const stale = written.filter((name) => {
      try {
        return !readFileSync(path.join(EXAMPLES, name)).equals(readFileSync(path.join(out, name)));
      } catch {
        return true;
      }
    });
    const extra = samples(EXAMPLES).filter((name) => !written.includes(name));
    expect(
      [
        ...stale.map((name) => `differs or is missing: ${name}`),
        ...extra.map((name) => `not written by the seed: ${name}`),
      ],
      `examples/ no longer matches what the seed writes. \`${REGENERATE}\` writes it again (from the repository root; data/ is not touched).`,
    ).toEqual([]);
  }, 120_000);
});
