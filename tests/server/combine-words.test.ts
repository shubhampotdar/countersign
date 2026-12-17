/**
 * A workspace's choice whether two edits to different sentences of one Word paragraph are combined
 * (the engine's way, on by default) or asked about as a conflict. Every document merge, merge
 * preview, merged-file diff and rebase of the workspace follows it, and the evidence of a merge
 * says which it used.
 */
import { readFileSync } from 'node:fs';
import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest';
import { parseDocx } from '../../src/engine/docx/parse';
import { markedCombined, shownCombined } from '../../src/server/bounds';
import { COMBINED_MARKED, ENTRIES_SHOWN, TEXT_SHOWN } from '../../src/shared/api/bounds';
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

/** A workspace with the lease, and a change request whose draft and Main changed different sentences of one paragraph. */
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
  // a paragraph of two sentences or more: the first word and the last are edits to different
  // sentences, which the engine combines (one sentence edited twice is asked about)
  const at = blocks.findIndex(
    (b) => b.kind === 'p' && b.text.split(' ').length >= 12 && b.text.includes('. '),
  );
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

describe('combining edits to different sentences of one paragraph', () => {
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

/** Turn the workspace's setting `combineWords`, as an owner does on its page. */
async function setWords(ws: number, combineWords: boolean): Promise<void> {
  const shown = (await ana.call('GET', `/workspaces/${ws}`)).json as { workspace: Workspace };
  const set = await ana.call('PATCH', `/workspaces/${ws}/settings`, {
    json: { combineWords, settingsRevision: shown.workspace.settingsRevision },
  });
  expect(set.status).toBe(200);
}

describe('a merge is of what its preview was worked out on', () => {
  interface Preview {
    mainVersionId: number;
    draftVersionId: number;
    combineWords: boolean | null;
    conflicts: { id: string }[];
  }
  const previewOf = async (crId: number, resolutions: Record<string, string> = {}) =>
    (await una.call('POST', `/change-requests/${crId}/merge-preview`, { json: { resolutions } }))
      .json as Preview;
  const send = (crId: number, preview: Preview, resolutions: Record<string, string>, pin = true) =>
    una.call('POST', `/change-requests/${crId}/merge`, {
      json: {
        resolutions,
        mainVersionId: preview.mainVersionId,
        draftVersionId: preview.draftVersionId,
        ...(pin ? { combineWords: preview.combineWords } : {}),
      },
    });

  it('says the setting a document merge was worked out with', async () => {
    const off = await wordsApart(false);
    expect((await previewOf(off.cr.id)).combineWords).toBe(false);
    const on = await wordsApart(true);
    expect((await previewOf(on.cr.id)).combineWords).toBe(true);
  });

  it('is refused when the setting changed since, and the decisions are not overridden', async () => {
    const { ws, cr, file, at } = await wordsApart(false);
    const preview = await previewOf(cr.id);
    // the decider keeps Main's paragraph
    const decided = Object.fromEntries(preview.conflicts.map((c) => [c.id, 'main']));
    const shown = await previewOf(cr.id, decided);
    const mainBefore = s.wf.file(file.id).mainVersionId;
    await setWords(ws, true);
    const refused = await send(cr.id, shown, decided);
    expect(refused.status, JSON.stringify(refused.json)).toBe(409);
    expect(refused.json).toMatchObject({ reason: 'changed_since_shown' });
    expect(s.wf.file(file.id).mainVersionId).toBe(mainBefore);
    // asked again, the preview has no conflict left, and the old decisions are named as gone
    const again = await previewOf(cr.id, decided);
    expect(again.combineWords).toBe(true);
    expect(again.conflicts).toEqual([]);
    expect(await textOfMain(file.id, at)).not.toContain('lastly.');
  });

  it('refuses decisions for conflicts it no longer has, whether or not it names the setting', async () => {
    const { ws, cr, file } = await wordsApart(false);
    const decided = Object.fromEntries(
      (await previewOf(cr.id)).conflicts.map((c) => [c.id, 'main']),
    );
    const shown = await previewOf(cr.id, decided);
    await setWords(ws, true);
    // a client that sends no setting is still not merged past the decisions it was given
    const refused = await send(cr.id, shown, decided, false);
    expect(refused.status, JSON.stringify(refused.json)).toBe(409);
    expect(refused.json).toMatchObject({
      reason: 'changed_since_shown',
      fields: [{ path: `resolutions.${Object.keys(decided)[0]}` }],
    });
    expect(s.wf.cr(cr.id).status).toBe('open');
    expect(s.wf.file(file.id).mainVersionId).toBe(shown.mainVersionId);
  });

  it('is refused when the setting changes while the merged file is being written', async () => {
    const { ws, cr, file, at } = await wordsApart(false);
    const decided = Object.fromEntries(
      (await previewOf(cr.id)).conflicts.map((c) => [c.id, 'branch']),
    );
    const shown = await previewOf(cr.id, decided);
    // the window: after the merge was worked out and checked against the preview, before it writes
    const run = s.wf.engine.run.bind(s.wf.engine);
    const spy = vi.spyOn(s.wf.engine, 'run').mockImplementation(async (name, args) => {
      if (name === 'writeMerge') await setWords(ws, true);
      return run(name, args);
    });
    try {
      const refused = await send(cr.id, shown, decided);
      expect(refused.status, JSON.stringify(refused.json).slice(0, 300)).toBe(409);
      expect(refused.json).toMatchObject({ reason: 'changed_since_shown' });
      expect(spy.mock.calls.some(([name]) => name === 'writeMerge')).toBe(true);
    } finally {
      spy.mockRestore();
    }
    // nothing landed: Main as it was, the request open, no merge recorded
    expect(s.wf.file(file.id).mainVersionId).toBe(shown.mainVersionId);
    expect(s.wf.cr(cr.id).status).toBe('open');
    expect(s.db.merges.succeeded(cr.id)).toBeUndefined();
    expect(await textOfMain(file.id, at)).not.toContain('lastly.');
  });

  it('merges as before when nothing changed since', async () => {
    const { cr, file, at, words } = await wordsApart(false);
    const conflict = (await previewOf(cr.id)).conflicts[0].id;
    const decided = { [conflict]: 'branch' };
    const reply = await send(cr.id, await previewOf(cr.id, decided), decided);
    expect(reply.status, JSON.stringify(reply.json).slice(0, 300)).toBe(200);
    expect(await textOfMain(file.id, at)).toBe([...words.slice(0, -1), 'lastly.'].join(' '));
  });
});

describe('the evidence of a document merge', () => {
  it('says whether words were combined only when the merge combined anything', async () => {
    const ws = s.wf.createWorkspace(`W${Math.random()}`, '', {
      members: { ana: 'owner', una: 'owner' },
    }).id;
    const file = await s.wf.addFile(ws, 'Lease.docx', LEASE, 'ana');
    const draft = s.wf.startDraft(file.id, 'only', 'ana');
    await s.wf.editDocDraft(draft.id, [{ index: 0, text: 'A new first line.' }], 'One', 'ana');
    const cr = await s.wf.openChangeRequest(draft.id, 'only', '', ['una'], 'ana');
    s.wf.review(cr.id, 'approved', '', 'una', s.wf.draft(draft.id).headVersionId);
    // Main has not moved: the draft becomes Main, nothing is combined
    await merged(cr.id, {});
    expect(await evidenceOf(cr.id)).not.toHaveProperty('combineWords');
  });
});

describe('the paragraphs a merge combined', () => {
  interface Combined {
    combined?: Array<{ block: number; text: string; clipped?: true }>;
    combinedCount?: number;
  }

  it('are listed by the preview and the merged-file diff, where they are in the merged file', async () => {
    const { cr, at, both } = await wordsApart();
    const preview = (
      await una.call('POST', `/change-requests/${cr.id}/merge-preview`, { json: {} })
    ).json as Combined;
    expect(preview.combined).toEqual([{ block: at, text: both }]);
    expect(preview).not.toHaveProperty('combinedCount');
    const diff = await una.call('POST', `/change-requests/${cr.id}/merged-diff`, {
      json: { resolutions: {} },
    });
    expect(diff.status, JSON.stringify(diff.json).slice(0, 300)).toBe(200);
    expect((diff.json as { combined?: number[] }).combined).toEqual([at]);
  });

  it('are not there when the workspace asks instead', async () => {
    const { cr } = await wordsApart(false);
    const preview = (
      await una.call('POST', `/change-requests/${cr.id}/merge-preview`, { json: {} })
    ).json as Combined;
    expect(preview).not.toHaveProperty('combined');
    const diff = (
      await una.call('POST', `/change-requests/${cr.id}/merged-diff`, {
        json: { resolutions: {} },
      })
    ).json as { combined?: number[] };
    expect(diff).not.toHaveProperty('combined');
  });

  it('are marked by a merged-file diff up to a bound, however large the document', async () => {
    const { cr } = await wordsApart();
    // a document whose merge combined more paragraphs than are marked: the merge as worked out,
    // with that many combined
    const many = Array.from({ length: COMBINED_MARKED + 50 }, (_, i) => ({
      block: i,
      text: `P${i}`,
    }));
    const computeMerge = s.wf.computeMerge.bind(s.wf);
    const spy = vi.spyOn(s.wf, 'computeMerge').mockImplementation(async (...args) => ({
      ...(await computeMerge(...args)),
      combined: many,
    }));
    try {
      const diff = await una.call('POST', `/change-requests/${cr.id}/merged-diff`, {
        json: { resolutions: {} },
      });
      expect(diff.status, JSON.stringify(diff.json).slice(0, 300)).toBe(200);
      const answer = diff.json as { combined?: number[]; combinedCount?: number };
      expect(answer.combined).toHaveLength(COMBINED_MARKED);
      expect(answer.combined?.slice(0, 3)).toEqual([0, 1, 2]);
      expect(answer.combinedCount).toBe(COMBINED_MARKED + 50);
    } finally {
      spy.mockRestore();
    }
    // the cut itself: the first so many, and how many only when cut
    const three = many.slice(0, 3);
    expect(markedCombined(three, 2)).toEqual({ combined: [0, 1], combinedCount: 3 });
    expect(markedCombined(three, 3)).toEqual({ combined: [0, 1, 2] });
    expect(markedCombined([], 3)).toEqual({});
  });

  it('are shown a page at a time, each clipped, with how many there are', () => {
    const many = Array.from({ length: ENTRIES_SHOWN + 5 }, (_, i) => ({
      block: i,
      text: i === 0 ? 'x'.repeat(TEXT_SHOWN + 10) : `Paragraph ${i}`,
    }));
    const shown = shownCombined(many);
    expect(shown.combined).toHaveLength(ENTRIES_SHOWN);
    expect(shown.combined?.[0]).toMatchObject({ block: 0, clipped: true });
    expect(shown.combined?.[0].text.length).toBeLessThanOrEqual(TEXT_SHOWN);
    expect(shown.combined?.[1]).toEqual({ block: 1, text: 'Paragraph 1' });
    expect(shown.combinedCount).toBe(ENTRIES_SHOWN + 5);
    expect(shownCombined(undefined)).toEqual({});
    expect(shownCombined([])).toEqual({});
  });
});
