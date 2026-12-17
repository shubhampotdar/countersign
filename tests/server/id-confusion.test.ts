/**
 * A version id from a file in another workspace gets the same answer as an id
 * that does not exist, wherever a request names a version in its path,
 * query or body: nobody learns which ids exist elsewhere.
 */
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import type { ChangeRequestRecord, DraftRecord, FileRecord } from '../../src/shared/api/records';
import type { PlacedCopy } from '../../src/shared/api/files';
import {
  addPeople,
  ApiClient,
  openTestServices,
  type Reply,
  startTestServer,
  type TestServer,
  type TestServices,
  shown,
  PATIENT_TEST_MS,
} from './harness';

const EXAMPLE = path.resolve('examples/Harbor Way Model - as sent.xlsx');
const MISSING = 999_999;

let services: TestServices;
let server: TestServer;
let ana: ApiClient;
let file: FileRecord;
let cr: ChangeRequestRecord;
let foreign = 0;

async function ok<T>(reply: Promise<Reply>): Promise<T> {
  const got = await reply;
  expect(got.status, JSON.stringify(got.json)).toBe(200);
  return got.json as T;
}

beforeAll(async () => {
  services = openTestServices({ demo: true });
  addPeople(services, [
    ['ana', 'Ana', 'Analyst'],
    ['vp', 'Vera', 'VP'],
  ]);
  const { wf } = services;
  const mine = wf.createWorkspace('Mine', '', { members: { ana: 'owner' } });
  const theirs = wf.createWorkspace('Theirs', '', { members: { vp: 'owner' } });
  const bytes = readFileSync(EXAMPLE);
  foreign = (await wf.addFile(theirs.id, 'Theirs.xlsx', bytes, 'vp')).mainVersionId;
  server = await startTestServer(services);
  ana = new ApiClient(server);
  const form = new FormData();
  form.append('file', new Blob([new Uint8Array(bytes)]), 'Model.xlsx');
  file = await ok(ana.call('POST', `/workspaces/${mine.id}/files`, { form }));
  const draft = await ok<DraftRecord>(ana.call('POST', `/files/${file.id}/drafts`, { json: {} }));
  await ok(
    ana.call('POST', `/drafts/${draft.id}/edits`, {
      json: {
        edits: [{ kind: 'set', sheet: 'Assumptions', addr: 'B4', input: '1' }],
        headVersionId: draft.headVersionId,
      },
    }),
  );
  cr = await ok(ana.call('POST', `/drafts/${draft.id}/change-request`, { json: { title: 'x' } }));
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  await services.close();
}, PATIENT_TEST_MS);

/** The answer to `url` with `{v}` replaced by a foreign id, and by one that does not exist. */
async function both(
  method: string,
  url: string,
  json?: (v: number) => unknown,
): Promise<[Reply, Reply]> {
  const at = (v: number) =>
    ana.call(method, url.replace('{v}', String(v)), json ? { json: json(v) } : {});
  return [await at(foreign), await at(MISSING)];
}

/** The words of an error reply. */
const words = (r: Reply): string => (r.json as { error: string }).error;

function same([elsewhere, missing]: [Reply, Reply]): void {
  expect(elsewhere.status).toBe(404);
  expect(missing.status).toBe(404);
  expect(words(elsewhere)).toBe(words(missing));
}

it('in what changed on Main since a version', async () => {
  same(await both('GET', `/files/${file.id}/since/{v}`));
});

it('in a change request’s diff, from either end', async () => {
  same(await both('GET', `/change-requests/${cr.id}/diff?from={v}`));
  same(await both('GET', `/change-requests/${cr.id}/diff?to={v}`));
});

it('in a returned copy made into a draft', async () => {
  const form = new FormData();
  form.append('file', new Blob([new Uint8Array(readFileSync(EXAMPLE))]), 'Model.xlsx');
  const placed = await ok<PlacedCopy>(ana.call('POST', `/files/${file.id}/place`, { form }));
  same(
    await both('POST', `/files/${file.id}/place/draft`, (v) => ({
      token: placed.token,
      versionId: v,
    })),
  );
});

/** The answers for a person on the instance outside the workspace, and for an id nobody has. */
async function people(
  method: string,
  url: string,
  json: (id: string) => unknown,
): Promise<[Reply, Reply]> {
  const at = (id: string) => ana.call(method, url, { json: json(id) });
  return [await at('vp'), await at('nobody_by_this_id')];
}

function alike([member, nobody]: [Reply, Reply]): void {
  expect(member.status).toBe(400);
  expect(nobody.status).toBe(400);
  expect(member.json).toMatchObject({ error: words(nobody) });
  expect(JSON.stringify(member.json)).not.toContain('Vera');
}

describe('a person who is not a member', () => {
  it('as a reviewer, gets the same answer whether or not the account exists', async () => {
    alike(
      await people('PUT', `/change-requests/${cr.id}/reviewers`, (id) => ({
        ...shown.reviewers(services, cr.id),
        reviewers: [id],
      })),
    );
  });

  it('as the impact approver, too', async () => {
    alike(
      await people('PATCH', `/workspaces/${file.workspaceId}/settings`, (id) => ({
        ...shown.settings(services, file.workspaceId),
        impactApprover: id,
        impactBps: 50,
      })),
    );
  });
});
