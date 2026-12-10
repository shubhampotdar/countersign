/**
 * The web's role walk (tests/web/role-walk.test.tsx) reads `access` for every
 * role on their own and someone else's draft and change request from a
 * fixture, as the web may not import the server. This builds the same walk
 * from the server's own lookups and `accessTo`, as the routes do, and fails
 * when the fixture no longer matches the rule.
 *
 * To write the fixture again after changing the rule:
 *   ACCESS_WALK_WRITE=1 npx vitest run tests/server/access-walk.test.ts
 * then format it with Prettier.
 */
import { readFileSync, writeFileSync } from 'node:fs';
import path from 'node:path';
import { afterAll, expect, it } from 'vitest';
import { accessTo, changeRequestAt, draftAt } from '../../src/server/api/access';
import { actorOf } from '../../src/server/auth/actor';
import { makeXlsx } from '../helpers';
import { addPeople, openTestServices } from './harness';

const FIXTURE = path.join(import.meta.dirname, '../web/fixtures/access-walk.json');
const ROLES = ['owner', 'editor', 'reviewer', 'viewer'] as const;
const WHOSE = [
  ['your own', 'me'],
  ['someone else’s', 'olga'],
] as const;

const s = openTestServices();
afterAll(() => s.close());

it('matches the fixture the web walks every role through', async () => {
  addPeople(s, [
    ['me', 'Me', 'Analyst'],
    ['olga', 'Olga', 'Analyst'],
  ]);
  const ws = s.wf.createWorkspace('W', '', { members: { me: 'owner', olga: 'editor' } });
  // as in the fixture: only owners merge, so the walk shows that refusal too
  s.wf.updateWorkspaceSettings(ws.id, { onlyOwnersMerge: true });
  const file = await s.wf.addFile(ws.id, 'Book.xlsx', await makeXlsx({ S: [[1]] }), 'me');
  // a draft and a change request by each, made while both could
  const mine: Record<string, { draft: number; cr: number }> = {};
  for (const [, author] of WHOSE) {
    const draft = s.wf.startDraft(file.id, author, author);
    await s.wf.editDraft(
      draft.id,
      [{ kind: 'set', sheet: 'S', addr: 'A1', input: '2' }],
      'e',
      author,
    );
    const cr = await s.wf.openChangeRequest(draft.id, author, '', [], author);
    mine[author] = { draft: draft.id, cr: cr.id };
  }
  const walk = [];
  for (const role of ROLES) {
    s.db.members.put(ws.id, 'me', role);
    const actor = actorOf(s.db, 'me');
    for (const [whose, author] of WHOSE) {
      for (const [thing, target, id] of [
        ['draft', draftAt(), mine[author].draft],
        ['change request', changeRequestAt(), mine[author].cr],
      ] as const) {
        const found = target.find(id, s.db);
        if (!found) throw new Error(`${thing} ${id} not found`);
        walk.push({ role, whose, thing, access: accessTo(actor, found) });
      }
    }
  }
  if (process.env.ACCESS_WALK_WRITE) writeFileSync(FIXTURE, `${JSON.stringify(walk, null, 2)}\n`);
  expect(JSON.parse(readFileSync(FIXTURE, 'utf8'))).toEqual(walk);
});
