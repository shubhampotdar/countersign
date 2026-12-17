/**
 * A route that acts on something a person was shown names what they were
 * shown, and is refused with 409 when it is no longer so, changing nothing:
 *
 * | route                          | pinned by                                        |
 * | ------------------------------ | ------------------------------------------------ |
 * | merge                          | `mainVersionId` and `draftVersionId`, from the preview |
 * | review                         | `versionId`, the draft version reviewed          |
 * | upload, save (workbook, document) | `headVersionId`, the draft version edited     |
 * | open a placed copy as a draft  | the draft's newest version when it was placed (kept with the token) |
 * | close a change request         | its status: refused unless open                  |
 * | reopen a change request        | its status: refused unless closed, and no other open on the draft |
 * | change reviewers, default reviewers | `shownReviewers`, the list replaced         |
 * | workspace settings             | `settingsRevision`                               |
 * | webhook changes                | `revision`                                       |
 *
 * Comments, replies and resolving a thread add to what is there or set it to
 * a state named in full, so there is nothing stale to act on.
 */
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { seal } from '../../src/server/secret-box';
import type { Reply } from './harness';
import { makeXlsx } from '../helpers';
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
const as: Record<string, ApiClient> = {};
let workspaceId = 0;

beforeAll(async () => {
  s = openTestServices();
  server = await startTestServer(s);
  const hash = await s.identity.passwords.hash('a long password');
  for (const id of ['ana', 'vp']) {
    s.db.users.insertAccount({
      id,
      name: id,
      title: '',
      team: '',
      initials: id[0].toUpperCase(),
      color: '#000',
      email: `${id}@example.com`,
      role: 'member',
      passwordHash: hash,
    });
    as[id] = new ApiClient(server);
    await as[id].call('POST', '/auth/sign-in', {
      json: { email: `${id}@example.com`, password: 'a long password' },
    });
  }
  workspaceId = s.wf.createWorkspace('Deals', '', { members: { ana: 'owner', vp: 'owner' } }).id;
}, PATIENT_TEST_MS);
afterAll(async () => {
  await server.close();
  s.close();
}, PATIENT_TEST_MS);

let n = 0;
/** A file whose Main has moved since a second request's draft started; that request approved. */
async function approvedRequest() {
  const { wf } = s;
  const file = await wf.addFile(
    workspaceId,
    `Book ${++n}.xlsx`,
    await makeXlsx({ S: [[1, 2]] }),
    'ana',
  );
  const crs = [];
  for (const [addr, input] of [
    ['A1', '10'],
    ['B1', '20'],
  ]) {
    const draft = wf.startDraft(file.id, addr, 'ana');
    await wf.editDraft(draft.id, [{ kind: 'set', sheet: 'S', addr, input }], addr, 'ana');
    const cr = await wf.openChangeRequest(draft.id, addr, '', [], 'ana');
    wf.review(cr.id, 'approved', '', 'vp', wf.draft(cr.draftId).headVersionId);
    crs.push(cr);
  }
  await wf.merge(crs[0].id, {}, 'vp');
  return { file, cr: crs[1], draftId: crs[1].draftId };
}

/** The versions a merge preview was worked out on, as the merge names them. */
const pins = ({
  mainVersionId,
  draftVersionId,
}: {
  mainVersionId: number;
  draftVersionId: number;
}) => ({
  mainVersionId,
  draftVersionId,
});

/** A draft of a new workbook with one version, and what each person may see of it. */
async function draftWithVersion() {
  const file = await s.wf.addFile(
    workspaceId,
    `Draft ${++n}.xlsx`,
    await makeXlsx({ S: [[1, 2]] }),
    'ana',
  );
  const draft = s.wf.startDraft(file.id, 'd', 'ana');
  await s.wf.editDraft(
    draft.id,
    [{ kind: 'set', sheet: 'S', addr: 'A1', input: '5' }],
    'v1',
    'ana',
  );
  return { file, draft };
}

/** Someone else adds a version: what was shown of the draft is no longer its newest. */
async function anotherVersion(draftId: number): Promise<void> {
  await s.wf.editDraft(
    draftId,
    [{ kind: 'set', sheet: 'S', addr: 'B1', input: '9' }],
    'theirs',
    'ana',
  );
}

const head = (draftId: number) => s.wf.draft(draftId).headVersionId;
/** Every event recorded so far: a refused write records none. */
const events = () =>
  (s.db as unknown as { sql: { get: (q: string) => { n: number } } }).sql.get(
    'SELECT count(*) AS n FROM events',
  ).n;
const versions = (draftId: number) => s.db.versions.countInDraft(draftId);

/** A webhook in the workspace, as an owner set it up. */
function webhook(): number {
  return s.db.webhooks.insert({
    workspaceId,
    url: 'https://hooks.example.test/a',
    description: '',
    events: JSON.stringify(['file.created']),
    active: true,
    secret: seal('whsec_test', s.db.instanceKeys.get('secret-box')),
    createdBy: 'ana',
  });
}

interface Stale {
  /** the call, made with what the person was shown */
  act: () => Promise<Reply>;
  /** what must not change */
  state: () => unknown;
}

const ROUTES: Array<[string, string, () => Promise<Stale>]> = [
  [
    'review, of a version no longer the newest',
    'head_moved',
    async () => {
      const { draft } = await draftWithVersion();
      const cr = await s.wf.openChangeRequest(draft.id, 'r', '', [], 'ana');
      const reviewed = head(draft.id);
      await anotherVersion(draft.id);
      return {
        act: () =>
          as.vp.call('POST', `/change-requests/${cr.id}/reviews`, {
            json: { state: 'approved', versionId: reviewed },
          }),
        state: () => s.db.reviews.ofChangeRequest(cr.id).length,
      };
    },
  ],
  [
    'upload, onto a draft that has a newer version',
    'head_moved',
    async () => {
      const { draft } = await draftWithVersion();
      const edited = head(draft.id);
      await anotherVersion(draft.id);
      const form = new FormData();
      form.append(
        'file',
        new Blob([new Uint8Array(await makeXlsx({ S: [[7, 8]] }))]),
        'Draft.xlsx',
      );
      form.append('message', 'mine');
      form.append('headVersionId', String(edited));
      return {
        act: () => as.ana.call('POST', `/drafts/${draft.id}/versions`, { form }),
        state: () => [versions(draft.id), head(draft.id)],
      };
    },
  ],
  [
    'saving workbook edits, onto a draft that has a newer version',
    'head_moved',
    async () => {
      const { draft } = await draftWithVersion();
      const edited = head(draft.id);
      await anotherVersion(draft.id);
      return {
        act: () =>
          as.ana.call('POST', `/drafts/${draft.id}/edits`, {
            json: {
              edits: [{ kind: 'set', sheet: 'S', addr: 'C1', input: '1' }],
              message: 'mine',
              headVersionId: edited,
            },
          }),
        state: () => [versions(draft.id), head(draft.id)],
      };
    },
  ],
  [
    'saving document edits, onto a draft that has a newer version',
    'head_moved',
    async () => {
      const lease = readFileSync(
        path.join(import.meta.dirname, '../../examples/Office Lease - as sent to tenant.docx'),
      );
      const file = await s.wf.addFile(workspaceId, `Lease ${++n}.docx`, lease, 'ana');
      const draft = s.wf.startDraft(file.id, 'd', 'ana');
      const edited = head(draft.id);
      await s.wf.addDraftVersion(
        draft.id,
        readFileSync(path.join(import.meta.dirname, '../../examples/Office Lease - edited.docx')),
        'theirs',
        'ana',
        'upload',
        'Lease.docx',
      );
      return {
        act: () =>
          as.ana.call('POST', `/drafts/${draft.id}/doc-edits`, {
            json: { blocks: [{ index: 0, text: 'Mine' }], message: 'mine', headVersionId: edited },
          }),
        state: () => [versions(draft.id), head(draft.id)],
      };
    },
  ],
  [
    'opening a placed copy into its draft, after a version was added to it',
    'head_moved',
    async () => {
      const { file, draft } = await draftWithVersion();
      const copy = await s.wf.stampedDownload(head(draft.id), 'ana');
      const form = new FormData();
      form.append('file', new Blob([new Uint8Array(copy)]), 'Draft.xlsx');
      const placed = (await as.ana.call('POST', `/files/${file.id}/place`, { form })).json as {
        token: string;
        version: { id: number };
      };
      await anotherVersion(draft.id);
      return {
        act: () =>
          as.ana.call('POST', `/files/${file.id}/place/draft`, {
            json: {
              token: placed.token,
              versionId: placed.version.id,
              name: '',
              message: '',
              originalName: 'Draft.xlsx',
            },
          }),
        state: () => [versions(draft.id), head(draft.id)],
      };
    },
  ],
  [
    'closing a change request someone else closed',
    'request_not_open',
    async () => {
      const { draft } = await draftWithVersion();
      const cr = await s.wf.openChangeRequest(draft.id, 'c', '', [], 'ana');
      s.wf.closeChangeRequest(cr.id, 'vp');
      return {
        act: () => as.ana.call('POST', `/change-requests/${cr.id}/close`),
        state: () => [s.wf.cr(cr.id).status, s.db.events.countOfChangeRequest(cr.id)],
      };
    },
  ],
  [
    'closing a draft someone else closed',
    'draft_not_active',
    async () => {
      const { draft } = await draftWithVersion();
      s.wf.closeDraft(draft.id, 'vp');
      return {
        act: () => as.ana.call('POST', `/drafts/${draft.id}/close`),
        state: () => [s.wf.draft(draft.id).status, events()],
      };
    },
  ],
  [
    'closing a draft that was merged',
    'draft_not_active',
    async () => {
      const { draft } = await draftWithVersion();
      const cr = await s.wf.openChangeRequest(draft.id, 'm', '', [], 'ana');
      s.wf.review(cr.id, 'approved', '', 'vp', head(draft.id));
      await s.wf.merge(cr.id, {}, 'vp');
      return {
        act: () => as.ana.call('POST', `/drafts/${draft.id}/close`),
        state: () => [s.wf.draft(draft.id).status, events()],
      };
    },
  ],
  [
    'reopening a change request while another is open on its draft',
    'already_exists',
    async () => {
      const { draft } = await draftWithVersion();
      const first = await s.wf.openChangeRequest(draft.id, 'first', '', [], 'ana');
      s.wf.closeChangeRequest(first.id, 'ana');
      const second = await s.wf.openChangeRequest(draft.id, 'second', '', [], 'ana');
      return {
        act: () => as.ana.call('POST', `/change-requests/${first.id}/reopen`),
        state: () => [s.wf.cr(first.id).status, s.wf.cr(second.id).status],
      };
    },
  ],
  [
    'setting a change request’s reviewers, after someone else changed them',
    'changed_since_shown',
    async () => {
      const { draft } = await draftWithVersion();
      const cr = await s.wf.openChangeRequest(draft.id, 'r', '', [], 'ana');
      const shown = s.db.reviewers.of(cr.id);
      s.wf.setReviewers(cr.id, ['vp'], 'ana');
      return {
        act: () =>
          as.ana.call('PUT', `/change-requests/${cr.id}/reviewers`, {
            json: { reviewers: [], shownReviewers: shown },
          }),
        state: () => s.db.reviewers.of(cr.id),
      };
    },
  ],
  [
    'setting a file’s default reviewers, after someone else changed them',
    'changed_since_shown',
    async () => {
      const { file } = await draftWithVersion();
      const shown = s.db.defaultReviewers.of(file.id);
      s.wf.setDefaultReviewers(file.id, ['vp'], 'ana');
      return {
        act: () =>
          as.ana.call('PUT', `/files/${file.id}/default-reviewers`, {
            json: { reviewers: [], shownReviewers: shown },
          }),
        state: () => s.db.defaultReviewers.of(file.id),
      };
    },
  ],
  [
    'changing workspace settings, after someone else changed them',
    'changed_since_shown',
    async () => {
      const ws = s.wf.createWorkspace(`Rules ${++n}`, '', {
        members: { ana: 'owner', vp: 'owner' },
      });
      const shown = s.wf.workspace(ws.id).settingsRevision;
      s.wf.updateWorkspaceSettings(ws.id, { requiredApprovals: 2 });
      return {
        act: () =>
          as.ana.call('PATCH', `/workspaces/${ws.id}/settings`, {
            json: { requireChecks: true, settingsRevision: shown },
          }),
        state: () => s.wf.workspace(ws.id),
      };
    },
  ],
  [
    'changing a webhook, after the server turned it off',
    'changed_since_shown',
    async () => {
      const id = webhook();
      const shown = s.db.webhooks.get(id)?.revision;
      s.db.webhooks.disable(id, new Date().toISOString(), 'Failing for a day');
      return {
        act: () =>
          as.ana.call('PATCH', `/webhooks/${id}`, { json: { description: 'CI', revision: shown } }),
        state: () => s.db.webhooks.get(id),
      };
    },
  ],
  [
    'replacing a webhook’s secret, after someone else replaced it',
    'changed_since_shown',
    async () => {
      const id = webhook();
      const shown = s.db.webhooks.get(id)?.revision;
      // the other owner's replacement: the secret they were shown is the one that works
      expect(
        (await as.vp.call('POST', `/webhooks/${id}/secret`, { json: { revision: shown } })).status,
      ).toBe(200);
      return {
        act: () => as.ana.call('POST', `/webhooks/${id}/secret`, { json: { revision: shown } }),
        state: () => s.db.webhooks.get(id),
      };
    },
  ],
  [
    'merge, after another merge moved Main',
    'main_moved',
    async () => {
      const { file, cr } = await approvedRequest();
      const shown = (
        await as.vp.call('POST', `/change-requests/${cr.id}/merge-preview`, {
          json: { resolutions: {} },
        })
      ).json as { mainVersionId: number; draftVersionId: number };
      // Main moves: another request on the file is merged
      const other = s.wf.startDraft(file.id, 'other', 'ana');
      await s.wf.editDraft(
        other.id,
        [{ kind: 'set', sheet: 'S', addr: 'C1', input: '30' }],
        'c',
        'ana',
      );
      const otherCr = await s.wf.openChangeRequest(other.id, 'c', '', [], 'ana');
      s.wf.review(otherCr.id, 'approved', '', 'vp', s.wf.draft(other.id).headVersionId);
      await s.wf.merge(otherCr.id, {}, 'vp');
      return {
        act: () =>
          as.vp.call('POST', `/change-requests/${cr.id}/merge`, {
            json: { resolutions: {}, ...pins(shown) },
          }),
        state: () => [s.wf.file(file.id).mainVersionId, s.wf.cr(cr.id).status],
      };
    },
  ],
  [
    'merge, after a version was added to the draft',
    'head_moved',
    async () => {
      const { file, cr, draftId } = await approvedRequest();
      const shown = (
        await as.vp.call('POST', `/change-requests/${cr.id}/merge-preview`, {
          json: { resolutions: {} },
        })
      ).json as { mainVersionId: number; draftVersionId: number };
      await s.wf.editDraft(
        draftId,
        [{ kind: 'set', sheet: 'S', addr: 'D1', input: '4' }],
        'd',
        'ana',
      );
      return {
        act: () =>
          as.vp.call('POST', `/change-requests/${cr.id}/merge`, {
            json: { resolutions: {}, ...pins(shown) },
          }),
        state: () => [s.wf.file(file.id).mainVersionId, s.wf.cr(cr.id).status],
      };
    },
  ],
];

describe.each(ROUTES)('%s', (_name, reason, stale) => {
  it('is refused with 409 and changes nothing', async () => {
    const { act, state } = await stale();
    const before = state();
    const reply = await act();
    expect(reply.status, JSON.stringify(reply.json)).toBe(409);
    expect(reply.json).toMatchObject({ reason });
    expect(state()).toEqual(before);
  });
});

it('audits a merge refused because what was shown moved, like any other refused merge', () => {
  const reasons = s.db.audit
    .newest({ action: 'merge-refused' }, 10)
    .map((e) => (JSON.parse(e.detail) as { reason: string }).reason);
  expect(reasons.toSorted()).toEqual(['head_moved', 'main_moved']);
});

it('says on a closed request’s page why it cannot be reopened, and which request is open instead', async () => {
  const { draft } = await draftWithVersion();
  const first = await s.wf.openChangeRequest(draft.id, 'first', '', [], 'ana');
  s.wf.closeChangeRequest(first.id, 'ana');
  type Page = { access: { refusals: { reopen?: string } }; openRequestId: number | null };
  const page = async (id: number) =>
    (await as.ana.call('GET', `/change-requests/${id}`)).json as Page;
  // closed, and nothing else open: it may be reopened
  expect((await page(first.id)).access.refusals.reopen).toBeUndefined();
  expect((await page(first.id)).openRequestId).toBeNull();
  const second = await s.wf.openChangeRequest(draft.id, 'second', '', [], 'ana');
  const closed = await page(first.id);
  expect(closed.access.refusals.reopen).toBe(
    'Another change request is open on this draft. Close it before reopening this one.',
  );
  expect(closed.openRequestId).toBe(second.id);
  // the open one has nothing to point at
  expect((await page(second.id)).openRequestId).toBeNull();
});

describe('a webhook’s revision', () => {
  it('stays the same after a change that changes nothing, and moves after one that does', async () => {
    const id = webhook();
    const at = s.db.webhooks.get(id)?.revision;
    const same = await as.ana.call('PATCH', `/webhooks/${id}`, {
      json: { description: '', revision: at },
    });
    expect(same.status).toBe(200);
    expect((same.json as { revision: number }).revision).toBe(at);
    const changed = await as.ana.call('PATCH', `/webhooks/${id}`, {
      json: { description: 'CI', revision: at },
    });
    expect((changed.json as { revision: number }).revision).toBe((at ?? 0) + 1);
  });

  it('is the new one in the answer to replacing the secret, and the next change can name it', async () => {
    const id = webhook();
    const at = s.db.webhooks.get(id)?.revision;
    const replaced = await as.ana.call('POST', `/webhooks/${id}/secret`, {
      json: { revision: at },
    });
    const now = (replaced.json as { webhook: { revision: number } }).webhook.revision;
    expect(now).toBe((at ?? 0) + 1);
    expect(now).toBe(s.db.webhooks.get(id)?.revision);
    const next = await as.ana.call('PATCH', `/webhooks/${id}`, {
      json: { description: 'CI', revision: now },
    });
    expect(next.status).toBe(200);
  });
});

/**
 * The rules form takes the newest rules after a `changed_since_shown`: one read gives
 * each value with what the next change names (the web track's rebase).
 */
/** Refused because what the person was shown changed. */
const refused = (reply: Reply) => {
  expect(reply.status, JSON.stringify(reply.json)).toBe(409);
  expect(reply.json).toMatchObject({ reason: 'changed_since_shown' });
};

describe('after changed since shown, one read gives the current value to make the change on', () => {
  it('workspace settings: GET /workspaces/:id has them and settingsRevision', async () => {
    const stale = s.wf.workspace(workspaceId).settingsRevision;
    s.wf.updateWorkspaceSettings(workspaceId, { requireChecks: true });
    refused(
      await as.ana.call('PATCH', `/workspaces/${workspaceId}/settings`, {
        json: { settingsRevision: stale, onlyOwnersMerge: true },
      }),
    );
    const { workspace } = (await as.ana.call('GET', `/workspaces/${workspaceId}`)).json as {
      workspace: { requireChecks: boolean; settingsRevision: number };
    };
    expect(workspace.requireChecks).toBe(true);
    const rebased = await as.ana.call('PATCH', `/workspaces/${workspaceId}/settings`, {
      json: { settingsRevision: workspace.settingsRevision, onlyOwnersMerge: true },
    });
    expect(rebased.status, JSON.stringify(rebased.json)).toBe(200);
    s.wf.updateWorkspaceSettings(workspaceId, { requireChecks: false, onlyOwnersMerge: false });
  });

  it('a file’s default reviewers: GET /files/:id has defaultReviewers', async () => {
    const file = await s.wf.addFile(
      workspaceId,
      `Rules ${++n}.xlsx`,
      await makeXlsx({ S: [[1]] }),
      'ana',
    );
    const put = (shownReviewers: string[], reviewers: string[]) =>
      as.ana.call('PUT', `/files/${file.id}/default-reviewers`, {
        json: { shownReviewers, reviewers },
      });
    expect((await put([], ['vp'])).status).toBe(200);
    refused(await put([], ['ana']));
    const { defaultReviewers } = (await as.ana.call('GET', `/files/${file.id}`)).json as {
      defaultReviewers: string[];
    };
    expect(defaultReviewers).toEqual(['vp']);
    expect((await put(defaultReviewers, [...defaultReviewers, 'ana'])).status).toBe(200);
  });

  it('a change request’s reviewers: GET /change-requests/:id has askedReviewers', async () => {
    const { cr } = await approvedRequest();
    const shownThen = s.db.reviewers.of(cr.id);
    const put = (shownReviewers: string[], reviewers: string[]) =>
      as.ana.call('PUT', `/change-requests/${cr.id}/reviewers`, {
        json: { shownReviewers, reviewers },
      });
    // someone else changes them: vp asked, or no longer asked
    const theirs = shownThen.includes('vp')
      ? shownThen.filter((id) => id !== 'vp')
      : [...shownThen, 'vp'];
    expect((await put(shownThen, theirs)).status).toBe(200);
    refused(await put(shownThen, shownThen));
    const { askedReviewers: now, reviewers } = (
      await as.ana.call('GET', `/change-requests/${cr.id}`)
    ).json as { askedReviewers: string[]; reviewers: Array<{ userId: string }> };
    expect(now.toSorted()).toEqual(theirs.toSorted());
    // the reviewer rows also name whoever reviewed without being asked: not the list to send
    expect(reviewers.map((r) => r.userId)).toContain('vp');
    expect((await put(now, now)).status).toBe(200);
  });

  it('a webhook: GET /workspaces/:id/webhooks has every one (at most 20) with its revision', async () => {
    const id = webhook();
    const stale = s.db.webhooks.get(id)?.revision;
    await as.vp.call('PATCH', `/webhooks/${id}`, {
      json: { description: 'theirs', revision: stale },
    });
    refused(
      await as.ana.call('PATCH', `/webhooks/${id}`, {
        json: { active: false, revision: stale },
      }),
    );
    const { items } = (await as.ana.call('GET', `/workspaces/${workspaceId}/webhooks`)).json as {
      items: Array<{ id: number; description: string; revision: number }>;
    };
    const current = items.find((w) => w.id === id);
    expect(current?.description).toBe('theirs');
    const rebased = await as.ana.call('PATCH', `/webhooks/${id}`, {
      json: { active: false, revision: current?.revision },
    });
    expect(rebased.status, JSON.stringify(rebased.json)).toBe(200);
  });
});
