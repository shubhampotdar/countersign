/**
 * A workspace's choice whether two edits to different words of one Word paragraph are combined
 * (the engine's way, on by default) or asked about as a conflict. Every document merge, merge
 * preview, merged-file diff and rebase of the workspace follows it, and the evidence of a merge
 * says which it used.
 */
import { readFileSync } from 'node:fs';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { parseDocx } from '../../src/engine/docx/parse';
import {
  ApiClient,
  openTestServices,
  startTestServer,
  type TestServer,
  type TestServices,
  PATIENT_TEST_MS,
} from './harness';

let s: TestServices;
let server: TestServer;
let ana: ApiClient;
let una: ApiClient;

const PASSWORD = 'a long password';
const LEASE = readFileSync('examples/Office Lease - as sent to tenant.docx');

async function account(id: string): Promise<ApiClient> {
  s.db.users.insertAccount({
    id,
    name: id,
    title: '',
    team: '',
    initials: id[0].toUpperCase(),
    color: '#000',
    email: `${id}@example.com`,
    role: 'member',
    passwordHash: await s.identity.passwords.hash(PASSWORD),
  });
  const client = new ApiClient(server);
  await client.call('POST', '/auth/sign-in', {
    json: { email: `${id}@example.com`, password: PASSWORD },
  });
  return client;
}

beforeAll(async () => {
  s = openTestServices();
  server = await startTestServer(s);
  ana = await account('ana');
  una = await account('una');
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  await s.close();
}, PATIENT_TEST_MS);

interface Workspace {
  id: number;
  combineWords: boolean;
  settingsRevision: number;
}

/** A workspace with the lease, and a change request whose draft and Main changed different words of one paragraph. */
async function wordsApart(combineWords?: boolean) {
  const ws = s.wf.createWorkspace(`W${Math.random()}`, '', {
    members: { ana: 'owner', una: 'owner' },
  }).id;
  if (combineWords !== undefined) {
    const shown = (await ana.call('GET', `/workspaces/${ws}`)).json as { workspace: Workspace };
    const set = await ana.call('PATCH', `/workspaces/${ws}/settings`, {
      json: { combineWords, settingsRevision: shown.workspace.settingsRevision },
    });
    expect(set.status, JSON.stringify(set.json)).toBe(200);
    expect((set.json as Workspace).combineWords).toBe(combineWords);
  }
  const file = await s.wf.addFile(ws, 'Lease.docx', LEASE, 'ana');
  const blocks = (await parseDocx(LEASE)).blocks;
  const at = blocks.findIndex((b) => b.kind === 'p' && b.text.split(' ').length >= 12);
  const words = blocks[at].text.split(' ');
  const mainText = ['Firstly', ...words.slice(1)].join(' ');
  const draftText = [...words.slice(0, -1), 'lastly.'].join(' ');
  const theirs = s.wf.startDraft(file.id, 'theirs', 'una');
  const mine = s.wf.startDraft(file.id, 'mine', 'ana');
  await s.wf.editDocDraft(theirs.id, [{ index: at, text: mainText }], 'Main', 'una');
  const first = await s.wf.openChangeRequest(theirs.id, 'first', '', ['ana'], 'una');
  s.wf.review(first.id, 'approved', '', 'ana', s.wf.draft(theirs.id).headVersionId);
  await s.wf.merge(first.id, {}, 'ana');
  const before = s.wf.draft(mine.id).headVersionId;
  await s.wf.editDocDraft(mine.id, [{ index: at, text: draftText }], 'Mine', 'ana');
  const cr = await s.wf.openChangeRequest(mine.id, 'second', '', ['una'], 'ana');
  s.wf.review(cr.id, 'approved', '', 'una', s.wf.draft(mine.id).headVersionId);
  const both = ['Firstly', ...words.slice(1, -1), 'lastly.'].join(' ');
  return { ws, file, cr, mine, at, both, before, words };
}

const conflictsOf = async (crId: number) =>
  (await ana.call('POST', `/change-requests/${crId}/merge-preview`, { json: {} })).json as {
    conflictCount: number;
    conflicts: { id: string; kind: string }[];
  };

async function merged(crId: number, resolutions: Record<string, string>) {
  const preview = (
    await una.call('POST', `/change-requests/${crId}/merge-preview`, { json: { resolutions } })
  ).json as { mainVersionId: number; draftVersionId: number };
  const { mainVersionId, draftVersionId } = preview;
  const reply = await una.call('POST', `/change-requests/${crId}/merge`, {
    json: { resolutions, mainVersionId, draftVersionId },
  });
  expect(reply.status, JSON.stringify(reply.json).slice(0, 300)).toBe(200);
}

const evidenceOf = async (crId: number) =>
  (
    (await ana.call('GET', `/change-requests/${crId}/evidence`)).json as {
      merge: { combineWords?: boolean } | null;
    }
  ).merge;

const textOfMain = async (fileId: number, index: number) =>
  (await parseDocx(await s.blobs.get(s.wf.version(s.wf.file(fileId).mainVersionId).blob))).blocks[
    index
  ].text;

describe('combining edits to different words of one paragraph', () => {
  it('is on in a new workspace', async () => {
    const ws = s.wf.createWorkspace('Fresh', '', { members: { ana: 'owner' } }).id;
    const shown = (await ana.call('GET', `/workspaces/${ws}`)).json as { workspace: Workspace };
    expect(shown.workspace.combineWords).toBe(true);
  });

  it('when on, merges both edits, says so, and the evidence says it was on', async () => {
    const { cr, file, at, both } = await wordsApart();
    const plan = await conflictsOf(cr.id);
    expect(plan.conflictCount).toBe(0);
    await merged(cr.id, {});
    expect(await textOfMain(file.id, at)).toBe(both);
    expect(await evidenceOf(cr.id)).toMatchObject({ combineWords: true });
  });

  it('when off, asks about the paragraph, merges as decided, and the evidence says it was off', async () => {
    const { cr, file, at, words } = await wordsApart(false);
    const plan = await conflictsOf(cr.id);
    expect(plan.conflictCount).toBe(1);
    // the merged-file diff shows the same merge
    const diff = await ana.call('POST', `/change-requests/${cr.id}/merged-diff`, {
      json: { resolutions: { [plan.conflicts[0].id]: 'branch' } },
    });
    expect(diff.status, JSON.stringify(diff.json).slice(0, 300)).toBe(200);
    expect(diff.json).toMatchObject({
      unresolved: 0,
      decided: [{ conflictId: plan.conflicts[0].id }],
    });
    await merged(cr.id, { [plan.conflicts[0].id]: 'branch' });
    expect(await textOfMain(file.id, at)).toBe([...words.slice(0, -1), 'lastly.'].join(' '));
    expect(await evidenceOf(cr.id)).toMatchObject({ combineWords: false });
  });

  it('is followed by a preview asked again after the setting changed', async () => {
    const { ws, cr } = await wordsApart(false);
    expect((await conflictsOf(cr.id)).conflictCount).toBe(1);
    const shown = (await ana.call('GET', `/workspaces/${ws}`)).json as { workspace: Workspace };
    await ana.call('PATCH', `/workspaces/${ws}/settings`, {
      json: { combineWords: true, settingsRevision: shown.workspace.settingsRevision },
    });
    expect((await conflictsOf(cr.id)).conflictCount).toBe(0);
  });

  it('is followed by a rebase', async () => {
    for (const combineWords of [true, false]) {
      const { mine, at, before, words } = await wordsApart(combineWords);
      // the draft's edit made again on the version before its own, onto its newest
      const preview = await ana.call('POST', `/drafts/${mine.id}/rebase-preview`, {
        json: {
          editedOn: before,
          onto: s.wf.draft(mine.id).headVersionId,
          blocks: [{ index: at, text: ['Plainly', ...words.slice(1)].join(' ') }],
        },
      });
      expect(preview.status, JSON.stringify(preview.json).slice(0, 300)).toBe(200);
      expect((preview.json as { conflictCount: number }).conflictCount).toBe(combineWords ? 0 : 1);
    }
  });

  it('is recorded with each change of the settings', async () => {
    const { ws } = await wordsApart(false);
    const event = s.db.audit
      .newest({ action: 'workspace-settings-changed' }, 50)
      .filter((e) => e.workspaceId === ws)
      .map((e) => JSON.parse(e.detail) as Record<string, unknown>);
    expect(event).toContainEqual(expect.objectContaining({ combineWords: false }));
  });
});
