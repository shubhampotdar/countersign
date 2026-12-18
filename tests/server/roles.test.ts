/**
 * D8 held against every route. The route walk checks, without a server, that
 * each route declares what it needs and that a route under a workspace's
 * things looks up the thing its path names. The role matrix then calls every
 * route in a workspace as an owner, an editor, a reviewer, a viewer, an
 * outsider and an instance administrator, over HTTP, through the real route
 * layer with handlers that do nothing, and checks who gets through, who gets
 * 403 and who gets the 404 of a thing that does not exist. The expectations
 * here are D8's table, written out again, not read from the policy.
 */
import { OWN_REVIEW } from '../../src/server/auth/policy';
import type { Server } from 'node:http';
import express from 'express';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import type { ErrorBody } from '../../src/shared/api/common';
import type { EndpointSpec } from '../../src/shared/api/endpoint';
import type { WorkspaceRole } from '../../src/shared/api/members';
import { apiRouter, apiRoutes } from '../../src/server/api';
import type { TargetKind } from '../../src/server/api/access';
import { FileReply, type Route } from '../../src/server/api/route';
import { createToken } from '../../src/server/auth/api-tokens';
import { Gate } from '../../src/server/auth/gate';
import { createInvitation } from '../../src/server/auth/invitations';
import { makeXlsx } from '../helpers';
import { requestContext } from '../../src/server/work/request-context';
import { ApiClient, openTestServices, type TestServices, PATIENT_TEST_MS } from './harness';

const key = (e: EndpointSpec): string => `${e.method} ${e.path}`;

const everyRoute = (): Route[] => {
  const real = openTestServices();
  const demo = openTestServices({ demo: true });
  const options = { examplesDir: 'examples', maxUploadBytes: 1, version: '0' };
  const routes = [...apiRoutes({ ...real, ...options }), ...apiRoutes({ ...demo, ...options })];
  real.close();
  demo.close();
  return routes;
};

/** The first part of a path that names a thing in a workspace, and the kind of thing. */
const THINGS: Record<string, TargetKind> = {
  workspaces: 'workspace',
  files: 'file',
  drafts: 'draft',
  'change-requests': 'change-request',
  versions: 'version',
  comments: 'comment',
  'key-outputs': 'key-output',
  invitations: 'invitation',
  webhooks: 'webhook',
  'webhook-deliveries': 'delivery',
};

/** Path parameters a route in a workspace leaves to its handler, and why that is safe. */
const LEFT_TO_HANDLER: Record<string, string> = {
  'GET /files/:id/since/:vid': 'the workflow refuses a version that is not of this file',
  'GET /change-requests/:id/conflicts/:conflictId':
    "the handler looks it up in the request's own merge",
};
/** Path parameters that name a person, not a thing in a workspace. */
const PEOPLE = new Set(['userId']);

describe('the route walk', () => {
  const routes = everyRoute();

  it('finds a permission on every route', () => {
    const without = routes.filter(
      (r) => !['public', 'signed-in', 'instance', 'workspace'].includes(r.permission?.kind),
    );
    expect(without.map((r) => key(r.endpoint))).toEqual([]);
  });

  it('opens to anyone exactly the routes the contract makes public', () => {
    const mismatched = routes.filter(
      (r) => (r.endpoint.access === 'public') !== (r.permission.kind === 'public'),
    );
    expect(mismatched.map((r) => key(r.endpoint))).toEqual([]);
  });

  it('looks up the thing each path names, in its workspace', () => {
    const wrong: string[] = [];
    for (const r of routes) {
      const { path } = r.endpoint;
      const named = /^\/([\w-]+)\/:(\w+)/.exec(path);
      const kind = named ? THINGS[named[1]] : undefined;
      const { permission } = r;
      if (!kind) {
        if (permission.kind === 'workspace') wrong.push(`${key(r.endpoint)}: names no workspace`);
        continue;
      }
      if (permission.kind !== 'workspace') {
        wrong.push(`${key(r.endpoint)}: in a workspace, but its permission is ${permission.kind}`);
        continue;
      }
      if (permission.target.kind !== kind)
        wrong.push(`${key(r.endpoint)}: looks up a ${permission.target.kind}, not a ${kind}`);
      const params = [...path.matchAll(/:(\w+)/g)].map((m) => m[1]);
      for (const param of params)
        if (
          !permission.target.params.includes(param) &&
          !PEOPLE.has(param) &&
          !LEFT_TO_HANDLER[key(r.endpoint)]
        )
          wrong.push(`${key(r.endpoint)}: :${param} is not checked`);
      for (const param of permission.target.params)
        if (!params.includes(param))
          wrong.push(`${key(r.endpoint)}: looks up :${param}, which is not in its path`);
    }
    expect(wrong).toEqual([]);
  });

  it('leaves administration to administrators', () => {
    const admin = routes.filter((r) => r.endpoint.path.startsWith('/admin/'));
    expect(admin.length).toBeGreaterThan(0);
    expect(
      admin
        .filter(
          (r) => r.permission.kind !== 'instance' || r.permission.action !== 'administer-instance',
        )
        .map((r) => key(r.endpoint)),
    ).toEqual([]);
  });
});

// ------------------------------------------------------------------ the role matrix

/**
 * What each route in a workspace needs, from D8: the least role, `own` for
 * what an editor may do to their own draft or change request and an owner to
 * anyone's, and `merge` (editors and owners, unless only owners may merge).
 */
type Need = WorkspaceRole | 'own' | 'merge';
const NEEDS: Record<string, Need> = {
  'PUT /files/:id/default-reviewers': 'owner',
  'POST /change-requests/:id/checks': 'editor',
  'GET /workspaces/:id/webhooks': 'owner',
  'POST /workspaces/:id/webhooks': 'owner',
  'PATCH /webhooks/:id': 'owner',
  'DELETE /webhooks/:id': 'owner',
  'POST /webhooks/:id/secret': 'owner',
  'POST /webhooks/:id/ping': 'owner',
  'GET /webhooks/:id/deliveries': 'owner',
  'GET /webhook-deliveries/:id': 'owner',
  'POST /webhook-deliveries/:id/redeliver': 'owner',
  'GET /workspaces/:id': 'viewer',
  'GET /workspaces/:id/files': 'viewer',
  'GET /workspaces/:id/change-requests': 'viewer',
  'GET /workspaces/:id/members': 'viewer',
  'POST /workspaces/:id/files': 'editor',
  'PATCH /workspaces/:id/settings': 'owner',
  'PATCH /workspaces/:id/members/:userId': 'owner',
  'DELETE /workspaces/:id/members/:userId': 'owner',
  'GET /workspaces/:id/invitations': 'owner',
  'POST /workspaces/:id/invitations': 'owner',
  'DELETE /invitations/:id': 'owner',

  'GET /files/:id': 'viewer',
  'GET /files/:id/versions': 'viewer',
  'GET /files/:id/drafts': 'viewer',
  'GET /files/:id/blame': 'viewer',
  'GET /files/:id/row-keys': 'viewer',
  'PUT /files/:id/row-keys': 'editor',
  'GET /files/:id/since/:vid': 'viewer',
  'POST /files/:id/drafts': 'editor',
  'POST /files/:id/place': 'editor',
  'POST /files/:id/place/draft': 'editor',
  'POST /files/:id/key-outputs': 'owner',
  'DELETE /key-outputs/:id': 'owner',

  'GET /versions/:id/view': 'viewer',
  'GET /versions/:id': 'viewer',
  'GET /versions/:id/sheet-window': 'viewer',
  'GET /versions/:id/cell-text': 'viewer',
  'GET /versions/:id/download': 'viewer',
  'GET /versions/:a/compare/:b': 'viewer',
  'GET /versions/:a/trace/:b': 'viewer',
  'GET /versions/:a/compare/:b/find': 'viewer',
  'POST /versions/:id/lock': 'owner',
  'POST /versions/:id/tag': 'owner',

  'GET /drafts/:id': 'viewer',
  'POST /drafts/:id/versions': 'own',
  'GET /drafts/:id/versions': 'viewer',
  'POST /drafts/:id/edits': 'own',
  'POST /drafts/:id/doc-edits': 'own',
  'POST /drafts/:id/rebase-preview': 'own',
  'POST /drafts/:id/rebase': 'own',
  'POST /drafts/:id/rebase-conflict': 'own',
  'POST /drafts/:id/change-request': 'own',
  'POST /drafts/:id/close': 'own',

  'GET /change-requests/:id': 'viewer',
  'GET /change-requests/:id/timeline': 'viewer',
  'GET /change-requests/:id/diff': 'viewer',
  'GET /change-requests/:id/evidence': 'viewer',
  'GET /change-requests/:id/evidence/list': 'viewer',
  'GET /change-requests/:id/redline': 'viewer',
  'GET /change-requests/:id/conflicts/:conflictId': 'viewer',
  'POST /change-requests/:id/comments': 'reviewer',
  'POST /comments/:id/resolve': 'reviewer',
  'POST /change-requests/:id/reviews': 'reviewer',
  'GET /change-requests/:id/threads': 'viewer',
  'GET /comments/:id/replies': 'viewer',
  'PUT /change-requests/:id/reviewers': 'own',
  'POST /change-requests/:id/close': 'own',
  'POST /change-requests/:id/reopen': 'own',
  'POST /change-requests/:id/rerun-checks': 'own',
  'POST /change-requests/:id/merge': 'merge',
  'POST /change-requests/:id/merge-preview': 'merge',
  'POST /change-requests/:id/merged-diff': 'merge',
};

const RANK: Record<WorkspaceRole, number> = { viewer: 0, reviewer: 1, editor: 2, owner: 3 };

type Whose = 'own' | 'other';
type Outcome = 'through' | 403 | 404;

/** D8: what `role` (null: not a member) gets for a route that needs `need`. */
function expected(need: Need, role: WorkspaceRole | null, whose: Whose): Outcome {
  if (!role) return 404;
  if (need === 'own') {
    if (role === 'owner') return 'through';
    return role === 'editor' && whose === 'own' ? 'through' : 403;
  }
  if (need === 'merge') return RANK[role] >= RANK.editor ? 'through' : 403;
  return RANK[role] >= RANK[need] ? 'through' : 403;
}

const PEOPLE_AND_ROLES: Array<[string, WorkspaceRole | null]> = [
  ['own', 'owner'],
  ['ed', 'editor'],
  ['rev', 'reviewer'],
  ['view', 'viewer'],
  ['out', null],
  // an instance administrator is not a member until they claim the workspace
  ['adm', null],
];

describe('the role matrix', () => {
  let services: TestServices;
  let server: Server;
  let api = '';
  const reached = new Set<EndpointSpec>();
  const as: Record<string, ApiClient> = {};
  const ids = {
    workspace: 0,
    file: 0,
    main: 0,
    draftHead: 0,
    draft: { own: 0, other: 0 },
    cr: { own: 0, other: 0 },
    comment: 0,
    keyOutput: 0,
    invitation: 0,
    webhook: 0,
    delivery: 0,
  };

  beforeAll(async () => {
    services = openTestServices();
    const { db, wf, identity } = services;
    const hash = await identity.passwords.hash('a long password');
    for (const [id] of PEOPLE_AND_ROLES)
      db.users.insertAccount({
        id,
        name: id,
        title: '',
        team: '',
        initials: id[0],
        color: '#000',
        email: `${id}@example.com`,
        role: id === 'adm' ? 'admin' : 'member',
        passwordHash: hash,
      });
    // the outsider has a workspace of their own, whose things are numbered first
    const theirs = wf.createWorkspace('Theirs', '', { owner: 'out' });
    await wf.addFile(theirs.id, 'Elsewhere.xlsx', await makeXlsx({ S: [['x', 1]] }), 'out');

    const ws = wf.createWorkspace('Deals', '', {
      members: { own: 'owner', ed: 'editor', rev: 'reviewer', view: 'viewer' },
    });
    ids.workspace = ws.id;
    const file = await wf.addFile(ws.id, 'Model.xlsx', await makeXlsx({ S: [['Rent', 1]] }), 'own');
    ids.file = file.id;
    ids.main = wf.file(file.id).mainVersionId;
    for (const [whose, author] of [
      ['own', 'ed'],
      ['other', 'own'],
    ] as const) {
      const draft = wf.startDraft(file.id, `${author}'s`, author);
      const edited = await makeXlsx({ S: [['Rent', whose === 'own' ? 2 : 3]] });
      await wf.addDraftVersion(draft.id, edited, 'Rent', author, 'upload', 'Model.xlsx');
      ids.draft[whose] = draft.id;
      ids.draftHead = wf.draft(draft.id).headVersionId;
      ids.cr[whose] = (await wf.openChangeRequest(draft.id, 'Rent', '', ['rev'], author)).id;
    }
    ids.comment = (await wf.addComment(ids.cr.own, 'Why?', null, null, 'rev')).id;
    ids.keyOutput = (
      await wf.addKeyOutput(file.id, { label: 'Rent', sheet: 'S', r: 1, c: 2 }, 'own')
    ).id;
    ids.invitation = createInvitation(
      identity,
      'own',
      ws.id,
      { email: 'new@example.com', role: 'viewer' },
      'http://x',
    ).invitation.id;
    ids.webhook = db.webhooks.insert({
      workspaceId: ws.id,
      url: 'http://127.0.0.1:9/hook',
      description: '',
      events: '["file.created"]',
      active: true,
      secret: 'sealed',
      createdBy: 'own',
    });
    ids.delivery = db.deliveries.queue({ webhookId: ids.webhook, event: 'ping' });

    // every route, through the real route layer; those in a workspace with handlers that do nothing
    const stubbed = apiRoutes({
      ...services,
      examplesDir: 'examples',
      maxUploadBytes: 1,
      version: '0',
    }).map((r): Route =>
      r.permission.kind !== 'workspace'
        ? r
        : {
            ...r,
            handle: () =>
              r.endpoint.response === 'file'
                ? new FileReply(Buffer.alloc(0), 'x', 'text/plain')
                : {},
          },
    );
    const gate = new Gate({ core: identity, baseUrl: undefined });
    const app = express();
    app.use((_req, res, next) => {
      res.locals.requestId = 'matrix';
      next();
    });
    // as app.ts does: a write settles in the request's context
    app.use(requestContext(() => 'matrix'));
    app.use(
      '/api',
      apiRouter(
        {
          wf,
          identity,
          gate,
          log: services.log,
          maxUploadBytes: 1024,
          version: '0',
          examplesDir: 'examples',
          checkResponses: false,
          onRoute: (endpoint) => reached.add(endpoint),
        },
        stubbed,
      ),
    );
    server = await new Promise<Server>((resolve) => {
      const s = app.listen(0, '127.0.0.1', () => resolve(s));
    });
    const address = server.address();
    api = `http://127.0.0.1:${typeof address === 'object' && address ? address.port : 0}/api`;
    for (const [id] of PEOPLE_AND_ROLES) {
      as[id] = new ApiClient({ api });
      const signedIn = await as[id].call('POST', '/auth/sign-in', {
        json: { email: `${id}@example.com`, password: 'a long password' },
      });
      expect(signedIn.status).toBe(200);
    }
  }, PATIENT_TEST_MS);

  afterAll(async () => {
    await new Promise((resolve) => server.close(resolve));
    services.close();
  }, PATIENT_TEST_MS);

  /** The path of `path` with each parameter filled in, for someone's own thing or another's. */
  function fill(path: string, whose: Whose, missing = false): string {
    const thing = /^\/([\w-]+)\//.exec(path)?.[1];
    return path.replace(/:(\w+)/g, (_, name: string) => {
      if (name === 'userId') return 'ed';
      if (missing) return '999999';
      if (name === 'vid' || name === 'a') return String(ids.main);
      if (name === 'b') return String(ids.draftHead);
      switch (thing) {
        case 'workspaces':
          return String(ids.workspace);
        case 'files':
          return String(ids.file);
        case 'versions':
          return String(ids.main);
        case 'drafts':
          return String(ids.draft[whose]);
        case 'change-requests':
          return String(ids.cr[whose]);
        case 'comments':
          return String(ids.comment);
        case 'key-outputs':
          return String(ids.keyOutput);
        case 'invitations':
          return String(ids.invitation);
        case 'webhooks':
          return String(ids.webhook);
        case 'webhook-deliveries':
          return String(ids.delivery);
        default:
          throw new Error(`no id for :${name} in ${path}`);
      }
    });
  }

  async function attempt(
    who: string,
    endpoint: EndpointSpec,
    path: string,
  ): Promise<{ outcome: Outcome | number; error?: string }> {
    reached.clear();
    const reply = await as[who].call(endpoint.method, path);
    if (reached.has(endpoint)) return { outcome: 'through' };
    const error = (reply.json as ErrorBody | undefined)?.error;
    return {
      outcome: reply.status === 403 || reply.status === 404 ? reply.status : reply.status,
      error,
    };
  }

  it('hands no file, evidence pack or redline to anyone outside the workspace', async () => {
    const downloads = [
      `/versions/${ids.main}/download`,
      `/change-requests/${ids.cr.own}/evidence`,
      `/change-requests/${ids.cr.other}/evidence`,
      `/change-requests/${ids.cr.own}/redline`,
      `/change-requests/${ids.cr.other}/redline`,
    ];
    // an instance administrator is outside it too, until they claim it
    for (const who of ['out', 'adm']) {
      for (const url of downloads) {
        const reply = await as[who].call('GET', url);
        expect(reply.status, `${who} ${url}`).toBe(404);
        expect(reply.headers.get('content-disposition'), `${who} ${url}`).toBeNull();
        expect(reply.headers.get('content-type'), `${who} ${url}`).toMatch(/^application\/json/);
      }
    }
    // and a viewer gets the file
    const file = await as.view.call('GET', `/versions/${ids.main}/download`);
    expect(file.status).toBe(200);
    expect(file.headers.get('content-disposition')).toMatch(/^attachment/);
  });

  it('covers every route in a workspace, and no other', () => {
    const inWorkspace = apiRoutes({
      ...services,
      examplesDir: 'examples',
      maxUploadBytes: 1,
      version: '0',
    })
      .filter((r) => r.permission.kind === 'workspace')
      .map((r) => key(r.endpoint));
    expect(inWorkspace.toSorted()).toEqual(Object.keys(NEEDS).toSorted());
  });

  it('lets each role do what D8 says, refuses a member with 403 and hides the workspace from others', async () => {
    const routes = apiRoutes({
      ...services,
      examplesDir: 'examples',
      maxUploadBytes: 1,
      version: '0',
    }).filter((r) => r.permission.kind === 'workspace');
    const wrong: string[] = [];
    for (const r of routes) {
      const need = NEEDS[key(r.endpoint)];
      const variants: Whose[] =
        need === 'own' || /\/(drafts|change-requests)\//.test(r.endpoint.path)
          ? ['own', 'other']
          : ['own'];
      for (const whose of variants) {
        const path = fill(r.endpoint.path, whose);
        // what anyone gets for a thing that is not there
        const gone = await attempt('own', r.endpoint, fill(r.endpoint.path, whose, true));
        for (const [who, role] of PEOPLE_AND_ROLES) {
          // nobody reviews their own change request (Ed wrote the own one, the owner the other)
          const ownReview =
            key(r.endpoint) === 'POST /change-requests/:id/reviews' &&
            who === (whose === 'own' ? 'ed' : 'own');
          const want = ownReview ? 403 : expected(need, role, whose);
          const got = await attempt(who, r.endpoint, path);
          const at = `${who} (${role ?? 'not a member'}) ${r.endpoint.method} ${path} [${whose}]`;
          if (got.outcome !== want)
            wrong.push(`${at}: wanted ${want}, got ${got.outcome} ${got.error ?? ''}`);
          else if (want === 404 && got.error !== gone.error)
            wrong.push(`${at}: 404 says “${got.error}”, but a missing one says “${gone.error}”`);
          else if (ownReview && got.error !== OWN_REVIEW)
            wrong.push(`${at}: 403 says “${got.error}”`);
          else if (
            want === 403 &&
            !ownReview &&
            !got.error?.startsWith(`You are a${role === 'editor' ? 'n' : ''} ${role}`)
          )
            wrong.push(`${at}: 403 says “${got.error}”`);
        }
      }
    }
    expect(wrong).toEqual([]);
  });

  it('lets only owners merge when the workspace says so', async () => {
    const merge = apiRoutes({
      ...services,
      examplesDir: 'examples',
      maxUploadBytes: 1,
      version: '0',
    }).find((r) => key(r.endpoint) === 'POST /change-requests/:id/merge');
    if (!merge) throw new Error('no merge route');
    services.wf.updateWorkspaceSettings(ids.workspace, { onlyOwnersMerge: true });
    try {
      const path = fill(merge.endpoint.path, 'own');
      expect(await attempt('ed', merge.endpoint, path)).toEqual({
        outcome: 403,
        error: 'You are an editor in this workspace; only its owners can merge here.',
      });
      expect((await attempt('own', merge.endpoint, path)).outcome).toBe('through');
    } finally {
      services.wf.updateWorkspaceSettings(ids.workspace, { onlyOwnersMerge: false });
    }
  });

  it('gives an API token no more than its owner’s role', async () => {
    const { secret } = createToken(services.identity, 'view', {
      name: 'Writer',
      scope: 'write',
      expiresAt: null,
    });
    const token = new ApiClient({ api }, { authorization: `Bearer ${secret}` });
    const upload = await token.call('POST', `/workspaces/${ids.workspace}/files`);
    expect(upload.status).toBe(403);
    expect((upload.json as ErrorBody).error).toBe(
      'You are a viewer in this workspace; only owners and editors can change files, drafts and change requests.',
    );
    expect((await token.call('GET', `/workspaces/${ids.workspace}`)).status).toBe(200);
  });
});
