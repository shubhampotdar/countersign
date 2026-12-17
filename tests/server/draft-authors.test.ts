/**
 * Whose draft it is (D8): an editor changes their own drafts and change
 * requests; changing someone else's takes an owner, by every route that can
 * do it, a returned copy included. And an approval never counts for a version
 * someone other than the request's author added after it.
 */
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { contractEndpoints } from '../../src/server/api/openapi';
import { ErrorBody } from '../../src/shared/api/common';
import { makeXlsx } from '../helpers';
import {
  ApiClient,
  openTestServices,
  startTestServer,
  type TestServer,
  type TestServices,
  shown,
  PATIENT_TEST_MS,
} from './harness';

let services: TestServices;
let server: TestServer;
const as: Record<string, ApiClient> = {};
let workspaceId = 0;
let fileId = 0;
let draftId = 0;
let crId = 0;

const SOMEONE_ELSES =
  'You are an editor in this workspace; only its owners can change someone else’s draft or change request.';

async function person(id: string, name: string): Promise<void> {
  services.db.users.insertAccount({
    id,
    name,
    title: '',
    team: '',
    initials: name[0],
    color: '#000',
    email: `${id}@example.com`,
    role: 'member',
    passwordHash: await services.identity.passwords.hash('a long password'),
  });
  as[id] = new ApiClient(server);
  const reply = await as[id].call('POST', '/auth/sign-in', {
    json: { email: `${id}@example.com`, password: 'a long password' },
  });
  expect(reply.status).toBe(200);
}

const head = (): number => services.db.drafts.get(draftId)?.headVersionId ?? 0;
const approvals = (): number => services.wf.mergeBlockers(crId).approvals;

const workbook = async (rent: number): Promise<Blob> =>
  new Blob([new Uint8Array(await makeXlsx({ S: [['Rent', rent]] }))]);

async function upload(who: string, rent: number): Promise<number> {
  const form = new FormData();
  form.append('file', await workbook(rent), 'Model.xlsx');
  form.append('message', `Rent ${rent}`);
  form.append('headVersionId', String(head()));
  return (await as[who].call('POST', `/drafts/${draftId}/versions`, { form })).status;
}

beforeAll(async () => {
  services = openTestServices();
  server = await startTestServer(services);
  for (const [id, name] of [
    ['ana', 'Ana Owner'],
    ['mo', 'Mo Author'],
    ['pri', 'Pri Editor'],
    ['eli', 'Eli Reviewer'],
  ])
    await person(id, name);
  workspaceId = services.wf.createWorkspace('Deals', '', {
    members: { ana: 'owner', mo: 'editor', pri: 'editor', eli: 'reviewer' },
  }).id;
  fileId = (
    await services.wf.addFile(
      workspaceId,
      'Model.xlsx',
      await makeXlsx({ S: [['Rent', 1]] }),
      'ana',
    )
  ).id;
  draftId = services.wf.startDraft(fileId, 'Rent', 'mo').id;
  await services.wf.addDraftVersion(
    draftId,
    await makeXlsx({ S: [['Rent', 2]] }),
    'Rent up',
    'mo',
    'upload',
    'Model.xlsx',
  );
  crId = (await services.wf.openChangeRequest(draftId, 'Rent goes up', '', ['eli'], 'mo')).id;
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  services.close();
}, PATIENT_TEST_MS);

/** Each route that changes a draft or change request, as `pri` would call it on `mo`'s. */
const AUTHOR_ONLY: Record<string, () => Promise<{ url: string; json?: unknown; form?: FormData }>> =
  {
    'POST /drafts/:id/versions': async () => {
      const form = new FormData();
      form.append('file', await workbook(3), 'Model.xlsx');
      form.append('message', 'Mine now');
      form.append('headVersionId', String(head()));
      return { url: `/drafts/${draftId}/versions`, form };
    },
    'POST /drafts/:id/edits': async () => ({
      url: `/drafts/${draftId}/edits`,
      json: {
        edits: [{ kind: 'set', sheet: 'S', addr: 'B1', input: '9' }],
        headVersionId: head(),
      },
    }),
    'POST /drafts/:id/doc-edits': async () => ({
      url: `/drafts/${draftId}/doc-edits`,
      json: { blocks: [{ index: 0, text: 'Mine now' }], headVersionId: head() },
    }),
    'POST /drafts/:id/rebase-preview': async () => ({
      url: `/drafts/${draftId}/rebase-preview`,
      json: {
        editedOn: head(),
        onto: head(),
        edits: [{ kind: 'set', sheet: 'S', addr: 'B1', input: '9' }],
      },
    }),
    'POST /drafts/:id/rebase': async () => ({
      url: `/drafts/${draftId}/rebase`,
      json: {
        editedOn: head(),
        onto: head(),
        edits: [{ kind: 'set', sheet: 'S', addr: 'B1', input: '9' }],
      },
    }),
    'POST /drafts/:id/rebase-conflict': async () => ({
      url: `/drafts/${draftId}/rebase-conflict`,
      json: {
        editedOn: head(),
        onto: head(),
        edits: [{ kind: 'set', sheet: 'S', addr: 'B1', input: '9' }],
        conflictId: 'cell|S|1|2',
      },
    }),
    'POST /drafts/:id/close': async () => ({ url: `/drafts/${draftId}/close` }),
    'POST /drafts/:id/change-request': async () => ({
      url: `/drafts/${draftId}/change-request`,
      json: { title: 'Mine' },
    }),
    // a copy returned into the draft it was made from
    'POST /files/:id/place/draft': async () => {
      const form = new FormData();
      form.append('file', await workbook(4), 'Model.xlsx');
      const placed = await as.pri.call('POST', `/files/${fileId}/place`, { form });
      expect(placed.status).toBe(200);
      return {
        url: `/files/${fileId}/place/draft`,
        json: { token: (placed.json as { token: string }).token, versionId: head() },
      };
    },
    'PUT /change-requests/:id/reviewers': async () => ({
      url: `/change-requests/${crId}/reviewers`,
      json: { ...shown.reviewers(services, crId), reviewers: ['ana'] },
    }),
    'POST /change-requests/:id/close': async () => ({ url: `/change-requests/${crId}/close` }),
    'POST /change-requests/:id/reopen': async () => ({ url: `/change-requests/${crId}/reopen` }),
    'POST /change-requests/:id/rerun-checks': async () => ({
      url: `/change-requests/${crId}/rerun-checks`,
    }),
  };

/** What any member whose role allows it may do to anyone's change request. */
const OPEN_TO_OTHERS = new Set([
  'POST /change-requests/:id/checks',
  'POST /change-requests/:id/comments',
  'POST /change-requests/:id/merge',
  'POST /change-requests/:id/merge-preview',
  'POST /change-requests/:id/merged-diff',
  'POST /change-requests/:id/reviews',
  'POST /comments/:id/resolve',
]);

describe('someone else’s draft', () => {
  it('names every route that can change a draft or a change request', () => {
    const changing = contractEndpoints()
      .map(({ endpoint: e }) => `${e.method} ${e.path}`)
      .filter(
        (key) =>
          !key.startsWith('GET ') &&
          (/ \/(drafts|change-requests|comments)\/:id/.test(key) || key.includes('/place/')),
      );
    expect(changing.filter((key) => !(key in AUTHOR_ONLY) && !OPEN_TO_OTHERS.has(key))).toEqual([]);
  });

  it('is changed by no route for an editor who is not its author, in the same words', async () => {
    const before = { head: head(), cr: services.db.changeRequests.get(crId) };
    const reviewers = services.db.reviewers.of(crId).toSorted();
    for (const [key, request] of Object.entries(AUTHOR_ONLY)) {
      const { url, json, form } = await request();
      const reply = await as.pri.call(key.split(' ')[0], url, { json, form });
      expect(reply.status, `${key}: ${JSON.stringify(reply.json)}`).toBe(403);
      expect(ErrorBody.parse(reply.json).error, key).toBe(SOMEONE_ELSES);
    }
    expect(head()).toBe(before.head);
    expect(services.db.changeRequests.get(crId)).toEqual(before.cr);
    expect(services.db.reviewers.of(crId).toSorted()).toEqual(reviewers);
    expect(services.db.drafts.get(draftId)?.status).toBe('active');
  });

  it('can still be changed by its author and by an owner', async () => {
    expect(await upload('mo', 5)).toBe(200);
    expect(await upload('ana', 6)).toBe(200);
  });
});

describe('an approval and a version added after it', () => {
  it('never counts for a version someone else added, whatever the setting', async () => {
    const settings = await as.ana.call('PATCH', `/workspaces/${workspaceId}/settings`, {
      json: { ...shown.settings(services, workspaceId), dismissStaleApprovals: false },
    });
    expect(settings.status, JSON.stringify(settings.json)).toBe(200);
    const approve = async (): Promise<void> => {
      const reply = await as.eli.call('POST', `/change-requests/${crId}/reviews`, {
        json: { state: 'approved', versionId: head() },
      });
      expect(reply.status).toBe(200);
    };
    await approve();
    expect(approvals()).toBe(1);
    // the author's own new version: the setting is off, so the approval stands
    expect(await upload('mo', 7)).toBe(200);
    expect(approvals()).toBe(1);
    // an owner's: it was not what was approved, nor the author's
    expect(await upload('ana', 8)).toBe(200);
    expect(approvals()).toBe(0);
  });
});

describe('a review', () => {
  it('must name the version it was given to', async () => {
    const reply = await as.eli.call('POST', `/change-requests/${crId}/reviews`, {
      json: { state: 'approved' },
    });
    expect(reply.status).toBe(400);
    expect(ErrorBody.parse(reply.json).fields?.map((f) => f.path)).toEqual(['versionId']);
  });
});
