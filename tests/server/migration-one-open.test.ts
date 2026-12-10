/**
 * Migration 10 holds one open change request per draft. Where an older
 * database has two open on one draft, the newer stays open and the older is
 * closed, and the close is on the record: on that request's timeline, by no
 * one, saying the upgrade closed it and why, and in the audit log.
 */
import { afterEach, beforeEach, expect, it } from 'vitest';
import type { Connection } from '../../src/server/db/connection';
import { CLOSE_EXTRA_OPEN_REQUESTS } from '../../src/server/db/migrations/010-one-open-request';
import { makeXlsx } from '../helpers';
import { addPeople, openTestServices, type TestServices } from './harness';

let s: TestServices;
beforeEach(() => {
  s = openTestServices();
  addPeople(s, [['ana', 'Ana', 'Analyst']]);
});
afterEach(() => s.close());

it('closes the older of two open requests on a draft, on its timeline and in the audit log', async () => {
  const ws = s.wf.createWorkspace('Deals', '', { members: { ana: 'owner' } });
  const file = await s.wf.addFile(ws.id, 'Book.xlsx', await makeXlsx({ S: [[1]] }), 'ana');
  const draft = s.wf.startDraft(file.id, 'edit', 'ana');
  await s.wf.editDraft(draft.id, [{ kind: 'set', sheet: 'S', addr: 'A1', input: '2' }], 'e', 'ana');
  const older = await s.wf.openChangeRequest(draft.id, 'First try', '', [], 'ana');
  // as an older server allowed: a second open request on the same draft
  const sql = (s.db as unknown as { sql: Connection }).sql;
  sql.exec('DROP INDEX idx_change_requests_one_open');
  const newer = sql.run(
    `INSERT INTO change_requests (number, workspace_id, file_id, draft_id, title, author_id, status, created_at, updated_at)
     SELECT number + 1, workspace_id, file_id, draft_id, 'Second try', author_id, 'open', created_at, updated_at
       FROM change_requests WHERE id = ?`,
    older.id,
  ).id;

  sql.exec(CLOSE_EXTRA_OPEN_REQUESTS);

  expect(s.db.changeRequests.get(older.id)?.status).toBe('closed');
  expect(s.db.changeRequests.get(newer)?.status).toBe('open');
  const closed = s.db.events.ofChangeRequest(older.id).filter((e) => e.type === 'cr.closed');
  expect(closed).toHaveLength(1);
  expect(closed[0].actorId).toBeNull();
  expect(JSON.parse(closed[0].data ?? '{}')).toEqual({
    note: `Closed by an upgrade: #${older.number + 1} is open on the same draft, and a draft may have only one open change request.`,
  });
  expect(s.db.events.ofChangeRequest(newer).some((e) => e.type === 'cr.closed')).toBe(false);
  const audited = s.db.audit.newest({ action: 'request-closed-by-upgrade' }, 10);
  expect(
    audited.map((e) => ({
      target: e.targetId,
      label: e.targetLabel,
      actor: e.actorId,
      ...JSON.parse(e.detail),
    })),
  ).toEqual([
    {
      target: String(older.id),
      label: `#${older.number} First try`,
      actor: null,
      reason: 'one_open_request_per_draft',
      keptOpen: older.number + 1,
    },
  ]);
});
