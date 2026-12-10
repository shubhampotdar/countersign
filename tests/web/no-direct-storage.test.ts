/**
 * The browser's storage is reached through kept.ts only: in the app, so the store has one way in
 * (memory first, storage the copy); in tests, through storage-modes.ts, so each test sets which
 * kind of storage it runs on.
 */
import { readdirSync, readFileSync } from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';

const DIRECT = /\b(sessionStorage|localStorage)\b/;

function filesUnder(dir: string): string[] {
  return readdirSync(dir, { withFileTypes: true }).flatMap((entry) => {
    const at = path.join(dir, entry.name);
    if (entry.isDirectory()) return filesUnder(at);
    return /\.(ts|tsx)$/.test(entry.name) ? [at] : [];
  });
}

const ALLOWED = new Set([
  path.join('src', 'web', 'kept.ts'),
  path.join('tests', 'web', 'storage-modes.ts'),
  path.join('tests', 'web', 'no-direct-storage.test.ts'),
]);

describe('storage is reached through kept.ts only', () => {
  it.each(['src/web', 'tests/web'])('in %s', (dir) => {
    const direct = filesUnder(dir).filter(
      (file) => !ALLOWED.has(path.normalize(file)) && DIRECT.test(readFileSync(file, 'utf8')),
    );
    expect(direct).toEqual([]);
  });
});
