/**
 * Every query the server makes finds its rows through an index, so no request
 * slows down as an instance grows. The queries are those the broadest suites
 * make, recorded as they are prepared; each one's plan is then read with
 * EXPLAIN QUERY PLAN against an empty database of the current schema.
 */
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { DatabaseSync } from 'node:sqlite';
import { afterAll, describe, expect, it } from 'vitest';
import { Db } from '../../src/server/db';

const seen = new Set<string>();
const prepare = DatabaseSync.prototype.prepare;
DatabaseSync.prototype.prepare = function (this: DatabaseSync, sql: string) {
  seen.add(sql.replace(/\s+/g, ' ').trim());
  return prepare.call(this, sql);
} as typeof prepare;

// the suites that reach every route and every step of the workflow
await import('./routes.test');
await import('./workflow.test');
await import('./members-and-audit.test');
await import('./merge-rules.test');

/**
 * Tables small by nature: the instance's own settings and keys, one row each,
 * and the schema's version. Scanning them costs nothing.
 */
const SMALL_TABLES = new Set(['instance', 'instance_keys', 'schema_migrations']);

/** A full scan that is deliberate, with the reason. */
const DELIBERATE: Array<[RegExp, string]> = [
  [
    /^SELECT 1 AS found FROM sqlite_master /,
    'the schema itself, read once when the database opens',
  ],
  [
    /^SELECT [\w, ]+ FROM users ORDER BY rowid$/,
    'the names of everyone, which replies that name people carry',
  ],
  [/WHERE cr\.status != 'closed'$/, 'once at startup, to prepare every open change request'],
  [/^(UPDATE|DELETE FROM) audit_events\b/, 'a test showing the audit log refuses changes'],
  [
    /^SELECT \* FROM workspaces ORDER BY id$/,
    'every workspace, for the seed and tests: no request asks for it',
  ],
  [
    /^SELECT \* FROM audit_events WHERE at [<>]=? \? ORDER BY id DESC LIMIT \?$/,
    'the audit log by date, newest first: an administrator’s search, read from the newest row',
  ],
  [
    /^INSERT OR IGNORE INTO merge_decisions \(merge_id, conflict_id, decision\) SELECT \?, json_extract\(value, '\$\.id'\), value FROM json_each\(\?\) WHERE /,
    'the decisions of the merge being written, read from the list it was given: no stored table is scanned',
  ],
  // one page in id order, newest or oldest first: read from the end of the table, and no further
  [/^SELECT \* FROM \w+ ORDER BY id (DESC |ASC )?LIMIT \?$/, 'a page in id order'],
];

interface PlanRow {
  detail: string;
}

/** The tables a query reads row by row, without an index. */
function scans(db: DatabaseSync, sql: string): string[] {
  const plan = db.prepare(`EXPLAIN QUERY PLAN ${sql}`).all() as unknown as PlanRow[];
  return plan
    .map((row) => /^SCAN (\w+)(?! USING (?:COVERING )?INDEX)(?!.*USING)/.exec(row.detail)?.[1])
    .filter((table): table is string => table !== undefined && !SMALL_TABLES.has(table));
}

describe('query plans', () => {
  afterAll(() => {
    const dir = mkdtempSync(path.join(tmpdir(), 'countersign-plans-'));
    try {
      const file = path.join(dir, 'plans.db');
      Db.open(file).close();
      const db = new DatabaseSync(file, { readOnly: true });
      const unindexed: string[] = [];
      for (const sql of seen) {
        if (!/^(SELECT|UPDATE|DELETE|INSERT|WITH)\b/i.test(sql)) continue;
        if (DELIBERATE.some(([pattern]) => pattern.test(sql))) continue;
        const tables = scans(db, sql);
        if (tables.length) unindexed.push(`${tables.join(', ')}: ${sql}`);
      }
      db.close();
      expect(seen.size).toBeGreaterThan(50);
      expect(unindexed).toEqual([]);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  it('are recorded from the suites above', () => {
    expect(seen.size).toBeGreaterThan(0);
  });
});
