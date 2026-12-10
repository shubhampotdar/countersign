// @vitest-environment jsdom
/**
 * The typed client: each call names an endpoint of the contract, and its method, path, query and
 * body come from that endpoint, so a page cannot ask for a path the server does not have.
 */
import { describe, expect, expectTypeOf, it } from 'vitest';
import { admin, changeRequests, demo, files, members, workspaces } from '../../src/shared/api';
import type { WorkspaceRecord } from '../../src/shared/api/records';
import { call, urlOf } from '../../src/web/api/call';
import { fakeApi } from './fake-api';
import { WORKSPACE_1 } from './fixtures/typed';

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
    const api = fakeApi({ '/files/2/place': { ok: true } });
    const form = new FormData();
    await call(files.placeCopy, { params: { id: 2 }, form });
    expect(api.calls[0]).toMatchObject({ method: 'POST', path: '/files/2/place' });
  });

  it('returns a download as a blob', async () => {
    fakeApi({ '/demo-files/Model.xlsx': () => new Response('bytes') });
    const blob = await call(demo.downloadDemoFile, { params: { name: 'Model.xlsx' } });
    expect(await blob.text()).toBe('bytes');
  });
});
