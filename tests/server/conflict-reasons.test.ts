/**
 * Every 409 names its conflict with a reason code, so a client can tell them
 * apart without reading the words (which stay). One test per reason.
 */
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import type { ConflictReason } from '../../src/shared/api/common';
import { HttpError } from '../../src/server/errors';
import { makeXlsx } from '../helpers';
import { addPeople, openTestServices, type TestServices } from './harness';

let s: TestServices;
let wsId = 0;

beforeEach(() => {
  s = openTestServices();
  addPeople(s, [
    ['ana', 'Ana', 'Analyst'],
    ['vp', 'Vera', 'VP'],
  ]);
  wsId = s.wf.createWorkspace('T', '', { members: { ana: 'owner', vp: 'reviewer' } }).id;
});
afterEach(() => s.close());

const set = (input: string) => [{ kind: 'set' as const, sheet: 'S', addr: 'A1', input }];

async function refusedWith(work: Promise<unknown> | (() => unknown), reason: ConflictReason) {
  const run = typeof work === 'function' ? Promise.resolve().then(work) : work;
  await expect(run).rejects.toMatchObject({ status: 409, extra: { reason } });
}

/** A file, a draft with one version, and its change request, approved. */
async function opened() {
  const file = await s.wf.addFile(wsId, 'Book.xlsx', await makeXlsx({ S: [[1]] }), 'ana');
  const draft = s.wf.startDraft(file.id, 'edit', 'ana');
  await s.wf.editDraft(draft.id, set('2'), 'e', 'ana');
  const cr = await s.wf.openChangeRequest(draft.id, 'edit', '', ['vp'], 'ana');
  s.wf.review(cr.id, 'approved', '', 'vp', s.wf.draft(s.wf.cr(cr.id).draftId).headVersionId);
  return { file, draft, cr };
}

describe('the reason of each 409', () => {
  it('head_moved: the draft has a newer version than the one the request names', async () => {
    const { draft, cr } = await opened();
    const seen = s.wf.draft(draft.id).headVersionId;
    await s.wf.editDraft(draft.id, set('3'), 'e', 'ana');
    await refusedWith(s.wf.editDraft(draft.id, set('4'), 'e', 'ana', seen), 'head_moved');
    await refusedWith(() => s.wf.review(cr.id, 'approved', '', 'vp', seen), 'head_moved');
  });

  it('request_not_open and draft_not_active: closed or merged', async () => {
    const { draft, cr } = await opened();
    await s.wf.merge(cr.id, {}, 'ana');
    await refusedWith(
      () =>
        s.wf.review(cr.id, 'approved', '', 'vp', s.wf.draft(s.wf.cr(cr.id).draftId).headVersionId),
      'request_not_open',
    );
    await refusedWith(s.wf.merge(cr.id, {}, 'ana'), 'request_not_open');
    await refusedWith(s.wf.editDraft(draft.id, set('5'), 'e', 'ana'), 'draft_not_active');
  });

  it('merge_blocked: the rules are not met', async () => {
    const { draft } = await opened();
    const other = s.wf.startDraft(s.wf.draft(draft.id).fileId, 'other', 'ana');
    await s.wf.editDraft(other.id, set('9'), 'e', 'ana');
    const cr = await s.wf.openChangeRequest(other.id, 'other', '', ['vp'], 'ana');
    await expect(s.wf.merge(cr.id, {}, 'ana')).rejects.toMatchObject({
      status: 409,
      extra: { reason: 'merge_blocked', blockers: expect.any(Array) },
    });
  });

  it('unresolved_conflicts: Main moved and both sides changed the same cell', async () => {
    const { file, cr } = await opened();
    const other = s.wf.startDraft(file.id, 'other', 'ana');
    await s.wf.editDraft(other.id, set('7'), 'e', 'ana');
    const first = await s.wf.openChangeRequest(other.id, 'other', '', ['vp'], 'ana');
    s.wf.review(
      first.id,
      'approved',
      '',
      'vp',
      s.wf.draft(s.wf.cr(first.id).draftId).headVersionId,
    );
    await s.wf.merge(first.id, {}, 'ana');
    await expect(s.wf.merge(cr.id, {}, 'ana')).rejects.toMatchObject({
      status: 409,
      extra: { reason: 'unresolved_conflicts', conflicts: [expect.anything()] },
    });
  });

  it('already_exists and unchanged', async () => {
    const { draft } = await opened();
    const book = await makeXlsx({ S: [[1]] });
    await refusedWith(s.wf.addFile(wsId, 'Book.xlsx', book, 'ana'), 'already_exists');
    await refusedWith(
      s.wf.openChangeRequest(draft.id, 'again', '', ['vp'], 'ana'),
      'already_exists',
    );
    const head = await s.blobs.get(s.wf.version(s.wf.draft(draft.id).headVersionId).blob);
    await refusedWith(
      s.wf.addDraftVersion(draft.id, head, 'same', 'ana', 'upload', 'Book.xlsx'),
      'unchanged',
    );
  });

  it('copy_expired: a copy token used already', async () => {
    const { file } = await opened();
    const version = s.wf.file(file.id).mainVersionId ?? 0;
    const changed = await makeXlsx({ S: [[5]] });
    const placed = await s.wf.placeCopy(file.id, changed, 'Book.xlsx', 'ana');
    await s.wf.draftFromCopy(file.id, placed.token, version, '', '', 'Book.xlsx', 'ana');
    await refusedWith(
      s.wf.draftFromCopy(file.id, placed.token, version, '', '', 'Book.xlsx', 'ana'),
      'copy_expired',
    );
  });

  it('other: any conflict not listed, and never a missing reason', () => {
    expect(new HttpError('conflict', 'x').extra).toEqual({ reason: 'other' });
    expect(new HttpError('conflict', 'x', { reason: 'main_moved' }).extra.reason).toBe(
      'main_moved',
    );
    expect(new HttpError('not_found', 'x').extra).toEqual({});
  });
});
