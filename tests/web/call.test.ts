// @vitest-environment jsdom
/**
 * The typed client: each call names an endpoint of the contract, and its method, path, query and
 * body come from that endpoint, so a page cannot ask for a path the server does not have.
 */
import { describe, expect, expectTypeOf, it, vi } from 'vitest';
import {
  admin,
  changeRequests,
  demo,
  drafts,
  identity,
  members,
  workspaces,
} from '../../src/shared/api';
import type { WorkspaceRecord } from '../../src/shared/api/records';
import { call, urlOf } from '../../src/web/api/call';
import { fakeApi } from './fake-api';
import { CR_5, WORKSPACE_1 } from './fixtures/typed';

describe('the typed client', () => {
  it('fills the path from the parameters, encoded, and adds the query', () => {
    expect(urlOf(members.removeMember, { params: { id: 3, userId: 'a/b c' } })).toBe(
      '/workspaces/3/members/a%2Fb%20c',
    );
    expect(
      urlOf(admin.listAuditEvents, {
        query: { action: 'sign-in', cursor: undefined, limit: '20' },
      }),
    ).toBe('/admin/audit?action=sign-in&limit=20');
    expect(urlOf(workspaces.getBootstrap, {})).toBe('/bootstrap');
  });

  it("sends the endpoint's method and JSON body, and returns its typed response", async () => {
    const api = fakeApi({ '/workspaces': WORKSPACE_1.workspace });
    const made = await call(workspaces.createWorkspace, { body: { name: 'Closing' } });
    expectTypeOf(made).toEqualTypeOf<WorkspaceRecord>();
    expect(made.id).toBe(WORKSPACE_1.workspace.id);
    expect(api.calls[0]).toMatchObject({
      method: 'POST',
      path: '/workspaces',
      body: { name: 'Closing' },
    });
  });

  it('sends a method without a body when the endpoint has none', async () => {
    const api = fakeApi({ '/change-requests/5/close': { ok: true } });
    await call(changeRequests.closeChangeRequest, { params: { id: 5 } });
    expect(api.calls[0]).toMatchObject({
      method: 'POST',
      path: '/change-requests/5/close',
      body: undefined,
    });
  });

  it('sends an upload as a form', async () => {
    const api = fakeApi({ '/drafts/2/versions': CR_5.head });
    const form = new FormData();
    form.append('file', new File(['x'], 'Model.xlsx'));
    form.append('message', 'New opex');
    form.append('headVersionId', '41');
    await call(drafts.uploadDraftVersion, { params: { id: 2 }, form });
    expect(api.calls[0]).toMatchObject({
      method: 'POST',
      path: '/drafts/2/versions',
      body: { message: 'New opex', headVersionId: '41' },
    });
  });

  it('returns a download as a blob', async () => {
    fakeApi({ '/demo-files/Model.xlsx': () => new Response('bytes') });
    const blob = await call(demo.downloadDemoFile, { params: { name: 'Model.xlsx' } });
    expect(await blob.text()).toBe('bytes');
  });
});

describe('answers outside the contract (review of B3)', () => {
  it('fail loudly in development and tests, naming the endpoint and the field', async () => {
    fakeApi({ '/me': { id: 'priya' } });
    const quiet = vi.spyOn(console, 'error').mockImplementation(() => undefined);
    await expect(call(identity.getMe)).rejects.toThrow(/GET \/me answered outside the contract/);
    expect(quiet).toHaveBeenCalled();
    quiet.mockRestore();
  });
});
