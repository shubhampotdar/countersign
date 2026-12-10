/**
 * Every route that changes anything makes its change one write, so a change
 * without its audit entry cannot exist (docs/architecture.md, "The commit is
 * the outcome"). Both checks take the routes from the router itself, so a
 * route is covered the day it is added:
 *
 * - each route with a method other than GET says how: its handler runs in the
 *   route's own transaction, settles its write, or stores nothing; a handler
 *   that waits on work cannot run in the route's transaction;
 * - the suites that reach every route are run again with the audit log made to
 *   fail inside each changing call: a call that tries to record what it did
 *   must answer 500 and leave nothing it wrote behind, and is then sent again
 *   for real so the suite goes on. A route that stores nothing must change
 *   nothing.
 */
import { DatabaseSync } from 'node:sqlite';
import { afterAll, describe, expect, it } from 'vitest';
import { PUBLIC } from '../../src/server/api/access';
import { apiRoutes } from '../../src/server/api/index';
import { OK, route, type Route, type Writes } from '../../src/server/api/route';
import { AuditEvents } from '../../src/server/db/tables/audit-events';
import { signOut } from '../../src/shared/api/identity';
import { ApiClient, openTestServices, type Reply } from './harness';

/** A route that says nothing true about how it writes, in words; null when it does. */
function wrongWrites(r: Route): string | null {
  const key = `${r.endpoint.method} ${r.endpoint.path}`;
  if (r.endpoint.method === 'GET')
    return r.writes === undefined ? null : `${key}: a read, yet declared as writing`;
  const writes: Writes | undefined = r.writes;
  if (writes !== 'in-transaction' && writes !== 'settles' && writes !== 'nothing')
    return `${key}: does not say how its change is made one write`;
  if (writes === 'in-transaction' && r.handle.constructor.name === 'AsyncFunction')
    return `${key}: waits on work, so it cannot run in the route's transaction: settle its write`;
  return null;
}

/** Each route of the API, by method and path pattern, outside the demo and in it. */
const TABLE = new Map<string, Route>();
for (const demo of [false, true]) {
  const s = openTestServices({ demo });
  for (const r of apiRoutes({ ...s, examplesDir: 'examples', maxUploadBytes: 1, version: '0' }))
    TABLE.set(`${r.endpoint.method} ${r.endpoint.path}`, r);
  s.close();
}

/** The route a call reaches. */
function routeOf(method: string, url: string): string {
  const path = url.split('?')[0].replace(/^\/api/, '');
  for (const key of TABLE.keys()) {
    const [m, pattern] = key.split(' ');
    const shape = new RegExp(`^${pattern.replace(/:\w+/g, '[^/]+')}$`);
    if (m === method && shape.test(path)) return key;
  }
  return `${method} ${path}`;
}

describe('every route that changes anything', () => {
  it('says how its change is made one write, and a handler that waits on work settles it', () => {
    expect([...TABLE.values()].map(wrongWrites).filter(Boolean)).toEqual([]);
  });

  it('is refused by this check when it waits on work and says nothing', () => {
    // the default for a route that changes anything is the route's own transaction
    const waits = route(signOut, PUBLIC, async () => OK);
    expect(waits.writes).toBe('in-transaction');
    expect(wrongWrites(waits)).toMatch(/waits on work/);
    expect(wrongWrites({ ...waits, writes: undefined })).toMatch(/does not say/);
    expect(wrongWrites(route(signOut, PUBLIC, () => OK))).toBeNull();
  });
});

// ---- the audit log made to fail inside each changing call of the suites below

const fault = { armed: false, tripped: 0 };
const add = AuditEvents.prototype.add;
AuditEvents.prototype.add = function (this: AuditEvents, event) {
  if (fault.armed) {
    fault.tripped++;
    throw new Error('The audit log failed (one-write.test.ts)');
  }
  return add.call(this, event);
};

/** Every database the suites open, as each prepares its first statement. */
const databases = new Set<DatabaseSync>();
const prepare = DatabaseSync.prototype.prepare;
DatabaseSync.prototype.prepare = function (this: DatabaseSync, sql: string) {
  databases.add(this);
  return prepare.call(this, sql);
} as typeof prepare;

/** Written on every request before any route runs: when a session or token was last used. */
const BEFORE_THE_ROUTE: Record<string, readonly string[]> = {
  sessions: ['last_seen_at', 'device', 'address'],
  api_tokens: ['last_used_at'],
};

/** Every row of every table of every open database, apart from BEFORE_THE_ROUTE. */
function snapshot(): Map<string, string> {
  const tables = new Map<string, string>();
  for (const db of databases) {
    if (!db.isOpen) continue;
    const names = prepare
      .call(db, "SELECT name FROM sqlite_master WHERE type = 'table' AND name NOT LIKE 'sqlite_%'")
      .all() as Array<{ name: string }>;
    for (const { name } of names) {
      const skip = BEFORE_THE_ROUTE[name] ?? [];
      const rows = (
        prepare.call(db, `SELECT * FROM "${name}"`).all() as Array<Record<string, unknown>>
      ).map((row) => Object.entries(row).filter(([column]) => !skip.includes(column)));
      tables.set(`${name}@${[...databases].indexOf(db)}`, JSON.stringify(rows));
    }
  }
  return tables;
}

/** The tables whose rows differ. */
function changed(before: Map<string, string>, after: Map<string, string>): string[] {
  return [...after.keys()]
    .filter((table) => before.has(table) && before.get(table) !== after.get(table))
    .map((table) => table.split('@')[0]);
}

const wrong: string[] = [];
/** routes a call reached while the audit log failed, with how often */
const faulted = new Map<string, number>();
/** routes that store nothing, seen to change nothing */
const storedNothing = new Set<string>();

const call = ApiClient.prototype.call;
ApiClient.prototype.call = async function (this: ApiClient, method, url, options = {}) {
  if (method === 'GET') return call.call(this, method, url, options);
  const key = routeOf(method, url);
  const before = snapshot();
  fault.armed = true;
  fault.tripped = 0;
  let reply: Reply;
  try {
    reply = await call.call(this, method, url, options);
  } finally {
    fault.armed = false;
  }
  if (fault.tripped) {
    faulted.set(key, (faulted.get(key) ?? 0) + 1);
    if (reply.status !== 500)
      wrong.push(`${key}: answered ${reply.status} when its audit entry could not be written`);
    const left = changed(before, snapshot());
    if (left.length) wrong.push(`${key}: left ${left.join(', ')} changed without its audit entry`);
    // for real, so the suite goes on
    return call.call(this, method, url, options);
  }
  if (TABLE.get(key)?.writes === 'nothing') {
    const left = changed(before, snapshot());
    if (left.length) wrong.push(`${key}: stores nothing, yet changed ${left.join(', ')}`);
    else storedNothing.add(key);
  }
  return reply;
};

// the suites that reach every route (routes.test.ts holds them to that) and every step of the workflow
await import('./routes.test');
await import('./workflow.test');
await import('./members-and-audit.test');
await import('./merge-rules.test');

describe('with the audit log failing inside each change', () => {
  afterAll(() => {
    AuditEvents.prototype.add = add;
    DatabaseSync.prototype.prepare = prepare;
    ApiClient.prototype.call = call;
  });

  it('answers 500 and leaves nothing written, on every route that records what it did', () => {
    expect(wrong).toEqual([]);
    // the routes that record what they did, each reached with its audit entry failing
    const audited = [...faulted.keys()].toSorted();
    expect(audited.length).toBeGreaterThan(25);
    for (const key of audited) expect(TABLE.has(key), key).toBe(true);
  });

  it('changes nothing on the routes that store nothing', () => {
    expect([...storedNothing].toSorted()).toEqual(
      [...TABLE.values()]
        .filter((r) => r.writes === 'nothing')
        .map((r) => `${r.endpoint.method} ${r.endpoint.path}`)
        .toSorted(),
    );
  });
});
