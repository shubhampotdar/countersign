/**
 * Whether an approval counts is worked out from facts when asked: it names a
 * version, and counts for the draft's newest version only if it names that
 * version, or if every version since was added by the request's author and
 * the workspace keeps approvals across the author's own versions. Nobody's
 * approval counts for content they wrote. Closing, reopening or anything
 * added while closed cannot change that, and a generated run of sequences
 * holds Main to it.
 */
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { buildEvidence } from '../../src/server/evidence';
import { makeXlsx } from '../helpers';
import { openTestServices, type TestServices, PATIENT_TEST_MS } from './harness';

let s: TestServices;
let workspaceId = 0;
/** every file starts as the same one-cell workbook: built once, not once a file */
let oneCell: Buffer;
/**
 * What a version holds is not what these tests are about, only who added it: each is uploaded
 * from a few workbooks built once (never the starting one, and never the one before it), not
 * written by the cell editor, which costs far more per version.
 */
const CONTENTS: Buffer[] = [];

const PEOPLE = { olga: 'owner', marcus: 'editor', elena: 'reviewer', rafa: 'reviewer' } as const;

beforeAll(async () => {
  oneCell = await makeXlsx({ S: [[1]] });
  for (let n = 2; n < 6; n++) CONTENTS.push(await makeXlsx({ S: [[n]] }));
  s = openTestServices();
  for (const id of Object.keys(PEOPLE))
    s.db.users.insertAccount({
      id,
      name: id[0].toUpperCase() + id.slice(1),
      title: '',
      team: '',
      initials: id[0],
      color: '#000',
      email: `${id}@example.com`,
      role: 'member',
      passwordHash: null,
    });
  workspaceId = s.wf.createWorkspace('Deals', '', { requireChecks: false, members: PEOPLE }).id;
}, PATIENT_TEST_MS);

afterAll(() => s.close());

let book = 0;
async function changeRequest(author = 'marcus', opener = author) {
  const file = await s.wf.addFile(workspaceId, `Book ${++book}.xlsx`, oneCell, 'olga');
  const draft = s.wf.startDraft(file.id, 'edit', author);
  await edit(draft.id, author);
  const cr = await s.wf.openChangeRequest(draft.id, 'edit', '', [], opener);
  return { fileId: file.id, draftId: draft.id, crId: cr.id };
}

let uploads = 0;
async function edit(draftId: number, who: string): Promise<number> {
  const content = CONTENTS[uploads++ % CONTENTS.length];
  return (await s.wf.addDraftVersion(draftId, content, 'edit', who, 'upload', 'Book.xlsx')).id;
}

const head = (draftId: number): number => s.wf.draft(draftId).headVersionId;
const approve = (crId: number, who: string, draftId: number) =>
  s.wf.review(crId, 'approved', '', who, head(draftId));
const counted = (crId: number): number => s.wf.mergeBlockers(crId).approvals;
const settings = (dismissStaleApprovals: boolean) =>
  s.wf.updateWorkspaceSettings(workspaceId, { dismissStaleApprovals });

describe('an approval of an earlier version', () => {
  it('does not survive closing, adding a version and reopening', async () => {
    settings(true);
    const { draftId, crId } = await changeRequest();
    approve(crId, 'elena', draftId);
    expect(counted(crId)).toBe(1);
    s.wf.closeChangeRequest(crId, 'marcus');
    const added = await edit(draftId, 'marcus');
    s.wf.closeChangeRequest(crId, 'marcus', true);
    expect(counted(crId)).toBe(0);
    await expect(s.wf.merge(crId, {}, 'olga')).rejects.toThrow(/Needs 1 more approval/);
    // the version added while it was closed is on its timeline
    const addedEvents = s.db.events
      .ofChangeRequest(crId)
      .filter((e) => e.type === 'cr.version_added')
      .map((e) => JSON.parse(e.data ?? '{}').versionId);
    expect(addedEvents).toContain(added);
  });

  it('carries over the author’s own later versions only when the workspace says so', async () => {
    settings(false);
    const { draftId, crId } = await changeRequest();
    approve(crId, 'elena', draftId);
    await edit(draftId, 'marcus');
    expect(counted(crId)).toBe(1);
    // an owner's version is not the author's: the approval stops there
    await edit(draftId, 'olga');
    expect(counted(crId)).toBe(0);
    const row = reviewer(crId, 'elena');
    expect(row.counts).toBe(false);
    expect(row.reason).toMatch(/added by Olga/);
  });
});

function reviewer(crId: number, userId: string) {
  const found = s.wf.approvalsOf(crId).get(userId);
  if (!found) throw new Error(`no row for ${userId}`);
  return found;
}

describe('the blocker for missing approvals', () => {
  it('says how many more are needed, from people who did not write the change', async () => {
    const { crId } = await changeRequest();
    expect(s.wf.mergeBlockers(crId).blockers).toContain(
      'Needs 1 more approval from someone who did not write this change.',
    );
    s.wf.updateWorkspaceSettings(workspaceId, { requiredApprovals: 2 });
    try {
      expect(s.wf.mergeBlockers(crId).blockers).toContain(
        'Needs 2 more approvals from people who did not write this change.',
      );
    } finally {
      s.wf.updateWorkspaceSettings(workspaceId, { requiredApprovals: 1 });
    }
  });
});

describe('an approval by someone who wrote part of the change', () => {
  it('is recorded and shown, and does not count', async () => {
    settings(true);
    const { draftId, crId } = await changeRequest();
    await edit(draftId, 'olga');
    approve(crId, 'olga', draftId);
    expect(counted(crId)).toBe(0);
    const row = reviewer(crId, 'olga');
    expect(row).toMatchObject({ review: { state: 'approved' }, counts: false });
    expect(row.reason).toBe(
      'Olga added a version to this draft, so their approval does not count.',
    );
    await expect(s.wf.merge(crId, {}, 'olga')).rejects.toThrow(/Needs 1 more approval/);
  });

  it('does not count when the draft’s writer approves a request someone else opened', async () => {
    const { draftId, crId } = await changeRequest('marcus', 'olga');
    approve(crId, 'marcus', draftId);
    expect(counted(crId)).toBe(0);
    approve(crId, 'elena', draftId);
    expect(counted(crId)).toBe(1);
  });

  it('cannot satisfy a required check, even as its named reporter', async () => {
    s.wf.updateWorkspaceSettings(workspaceId, {
      requiredChecks: ['Lint'],
      requiredCheckReporters: { Lint: 'olga' },
    });
    try {
      const { draftId, crId } = await changeRequest();
      await edit(draftId, 'olga');
      await s.wf.reportCheck(
        crId,
        { name: 'Lint', status: 'passed', summary: '', detailsUrl: null },
        'olga',
      );
      expect(s.wf.expectedChecks(crId)).toEqual(['Lint']);
    } finally {
      s.wf.updateWorkspaceSettings(workspaceId, { requiredChecks: [], requiredCheckReporters: {} });
    }
  });
});

/** A small seeded generator, so a failure can be run again. */
function random(seed: number): () => number {
  let x = seed;
  return () => {
    x = (x * 1_103_515_245 + 12_345) % 2_147_483_648;
    return x / 2_147_483_648;
  };
}

/**
 * The rule as the test states it, apart from the code: a reviewer who wrote
 * none of it approved some version, and every version from there to the one
 * merged was the author's, with approvals kept across the author's versions.
 */
function covered(crId: number, draftId: number, merged: number, keepAcross: boolean): boolean {
  const cr = s.wf.cr(crId);
  const versions = s.db.versions.ofDraft(draftId, 'oldest first');
  const writers = new Set([cr.authorId, ...versions.map((v) => v.authorId)]);
  const latest = new Map<string, { state: string; versionId: number }>();
  for (const r of s.db.reviews.ofChangeRequest(crId)) latest.set(r.userId, r);
  const at = versions.findIndex((v) => v.id === merged);
  return [...latest].some(([userId, r]) => {
    if (writers.has(userId) || r.state !== 'approved') return false;
    if (r.versionId === merged) return true;
    const from = versions.findIndex((v) => v.id === r.versionId);
    if (!keepAcross || from < 0 || from > at) return false;
    return versions.slice(from + 1, at + 1).every((v) => v.authorId === cr.authorId);
  });
}

describe('an approval by someone who may no longer review', () => {
  it('stops counting when they leave the workspace or are made a viewer, and says why', async () => {
    for (const change of ['removed', 'viewer'] as const) {
      const { draftId, crId } = await changeRequest();
      approve(crId, 'elena', draftId);
      expect(counted(crId)).toBe(1);
      if (change === 'removed') s.db.members.remove(workspaceId, 'elena');
      else s.db.members.put(workspaceId, 'elena', 'viewer');
      try {
        expect(counted(crId)).toBe(0);
        expect(s.wf.approvalsOf(crId).get('elena')).toMatchObject({
          counts: false,
          reason:
            change === 'removed'
              ? 'Elena is no longer a member of this workspace, so their approval does not count.'
              : 'Elena may no longer review in this workspace, so their approval does not count.',
        });
        await expect(s.wf.merge(crId, {}, 'olga')).rejects.toThrow(/Needs 1 more approval/);
      } finally {
        s.db.members.put(workspaceId, 'elena', 'reviewer');
      }
      // back as a reviewer, the same approval counts again: it is worked out when asked
      expect(counted(crId)).toBe(1);
    }
  });
});

describe('one open change request per draft', () => {
  it('refuses to reopen one while another is open on the draft, or once the draft is merged', async () => {
    const { draftId, crId: first } = await changeRequest();
    s.wf.closeChangeRequest(first, 'marcus');
    const second = (await s.wf.openChangeRequest(draftId, 'again', '', [], 'marcus')).id;
    expect(() => s.wf.closeChangeRequest(first, 'marcus', true)).toThrow(
      expect.objectContaining({ status: 409, extra: { reason: 'already_exists' } }),
    );
    approve(second, 'elena', draftId);
    await s.wf.merge(second, {}, 'olga');
    expect(() => s.wf.closeChangeRequest(first, 'marcus', true)).toThrow(
      expect.objectContaining({ status: 409, extra: { reason: 'draft_not_active' } }),
    );
  });

  it('is held by the database too', async () => {
    const { draftId, crId: first } = await changeRequest();
    s.wf.closeChangeRequest(first, 'marcus');
    await s.wf.openChangeRequest(draftId, 'again', '', [], 'marcus');
    expect(() => s.db.changeRequests.setStatus(first, 'open')).toThrow(/UNIQUE/);
  });

  it('refuses to merge a draft that is already merged, whatever the request says', async () => {
    const { draftId, crId } = await changeRequest();
    approve(crId, 'elena', draftId);
    s.db.drafts.setStatus(draftId, 'merged');
    await expect(s.wf.merge(crId, {}, 'olga')).rejects.toMatchObject({
      status: 409,
      extra: { reason: 'draft_not_active' },
    });
  });
});

describe('the evidence pack', () => {
  it('says which approvals counted at the merge, and why the others did not, as they stood then', async () => {
    const { draftId, crId } = await changeRequest();
    await edit(draftId, 'olga'); // olga wrote part of it: her approval does not count
    approve(crId, 'olga', draftId);
    approve(crId, 'elena', draftId);
    s.wf.review(crId, 'changes_requested', 'one thing', 'rafa', head(draftId));
    approve(crId, 'rafa', draftId); // a later review replaces the earlier
    await s.wf.merge(crId, {}, 'olga');
    // what happens after the merge does not change what counted at it
    s.db.members.put(workspaceId, 'elena', 'viewer');
    try {
      const pack = await buildEvidence(s.wf, crId, 'olga');
      expect(
        pack.reviews.map((r) => [r.reviewer?.id, r.decision, r.countedAtMerge, r.notCountedReason]),
      ).toEqual([
        [
          'olga',
          'approved',
          false,
          'Olga added a version to this draft, so their approval does not count.',
        ],
        ['elena', 'approved', true, null],
        ['rafa', 'changes requested', null, null],
        ['rafa', 'approved', true, null],
      ]);
    } finally {
      s.db.members.put(workspaceId, 'elena', 'reviewer');
    }
  });
});

describe('generated sequences', () => {
  type Step =
    'approve elena' | 'approve olga' | 'add marcus' | 'add olga' | 'close' | 'reopen' | 'merge';
  const STEPS: Step[] = [
    'approve elena',
    'approve olga',
    'add marcus',
    'add olga',
    'close',
    'reopen',
    'merge',
  ];

  for (const keepAcross of [false, true])
    it(`never puts on Main a version no counted approval covers (${keepAcross ? 'kept across the author’s versions' : 'dismissed'})`, async () => {
      settings(!keepAcross);
      const next = random(keepAcross ? 7 : 11);
      let merges = 0;
      for (let run = 0; run < 40; run++) {
        const { draftId, crId } = await changeRequest();
        for (let i = 0; i < 12; i++) {
          const step = STEPS[Math.floor(next() * STEPS.length)];
          const open = s.wf.cr(crId).status === 'open';
          try {
            if (step === 'approve elena' && open) approve(crId, 'elena', draftId);
            if (step === 'approve olga' && open) approve(crId, 'olga', draftId);
            if (step === 'add marcus') await edit(draftId, 'marcus');
            if (step === 'add olga') await edit(draftId, 'olga');
            if (step === 'close' && open) s.wf.closeChangeRequest(crId, 'marcus');
            if (step === 'reopen' && !open) s.wf.closeChangeRequest(crId, 'marcus', true);
            if (step === 'merge' && open) {
              const before = head(draftId);
              const main = await s.wf.merge(crId, {}, 'olga');
              expect(main.blob).toBe(s.wf.version(before).blob);
              expect(covered(crId, draftId, before, keepAcross), `run ${run}`).toBe(true);
              merges++;
              break;
            }
          } catch (e) {
            // a refusal is the rules at work; anything else is a fault
            if (!(e instanceof Error) || !('status' in e)) throw e;
          }
        }
      }
      // the run must reach the merge often enough to mean something
      expect(merges).toBeGreaterThan(3);
    });
});
