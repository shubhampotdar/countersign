/**
 * What each route needs (D8): its permission, declared beside it as the
 * route is made (`route(endpoint, permission, handle)`), and checked by the
 * route layer before it reads the request's body.
 *
 * A route in a workspace names the action it performs and the thing its path
 * points at (a file, a draft, a change request...), and that thing leads to
 * its workspace. Someone who is not a member gets the same 404 as for a thing
 * that does not exist, word for word, so nothing tells them apart.
 */
import type { WorkspaceAccess, WorkspaceAction } from '../../shared/api/members';
import { actorOf } from '../auth/actor';
import {
  type Actor,
  decide,
  type InstanceAction,
  type Resource,
  WORKSPACE_ACTIONS,
} from '../auth/policy';
import type { Db } from '../db';
import type { WorkspaceRow } from '../db/tables/workspaces';
import { HttpError } from '../errors';

/** The kinds of thing a path can point at, each in exactly one workspace. */
export type TargetKind =
  | 'workspace'
  | 'file'
  | 'draft'
  | 'change-request'
  | 'version'
  | 'comment'
  | 'key-output'
  | 'invitation'
  | 'webhook'
  | 'delivery';

/** A thing a route acts on: its workspace and, for drafts and change requests, whose it is. */
export interface Found {
  workspace: WorkspaceRow;
  authorId?: string;
  /** a change request's: who opened it */
  requestBy?: string;
}

/** How a route finds what it acts on, from its parsed path parameters. */
export interface Target {
  kind: TargetKind;
  /** the path parameters it reads; every one is an id of this kind */
  params: readonly string[];
  /** what a missing one is called in a 404, as the workflow says it */
  missing: string;
  find(id: number, db: Db): Found | undefined;
}

export type Permission =
  /** anyone, signed in or not: signing in, setup, the instance's facts */
  | { kind: 'public' }
  /** a signed-in person, about themselves: their account, sessions, tokens */
  | { kind: 'signed-in' }
  | { kind: 'instance'; action: InstanceAction }
  | { kind: 'workspace'; action: WorkspaceAction; target: Target };

export const PUBLIC: Permission = { kind: 'public' };
export const SIGNED_IN: Permission = { kind: 'signed-in' };
export const instance = (action: InstanceAction): Permission => ({ kind: 'instance', action });
export const inWorkspace = (action: WorkspaceAction, target: Target): Permission => ({
  kind: 'workspace',
  action,
  target,
});

function workspaceOf(db: Db, id: number | undefined): WorkspaceRow | undefined {
  return id === undefined ? undefined : db.workspaces.get(id);
}

function fileWorkspace(db: Db, fileId: number | undefined): WorkspaceRow | undefined {
  return workspaceOf(db, fileId === undefined ? undefined : db.files.get(fileId)?.workspaceId);
}

function found(workspace: WorkspaceRow | undefined, authorId?: string): Found | undefined {
  return workspace && { workspace, ...(authorId === undefined ? {} : { authorId }) };
}

function lookup(
  kind: TargetKind,
  missing: string,
  find: Target['find'],
): (...params: string[]) => Target {
  return (...params) => ({ kind, params: params.length ? params : ['id'], missing, find });
}

/** `:id` is a workspace. */
export const workspaceAt = lookup('workspace', 'Workspace not found', (id, db) =>
  found(db.workspaces.get(id)),
);
export const fileAt = lookup('file', 'File not found', (id, db) => found(fileWorkspace(db, id)));
export const draftAt = lookup('draft', 'Draft not found', (id, db) => {
  const draft = db.drafts.get(id);
  return draft && found(fileWorkspace(db, draft.fileId), draft.createdBy);
});
export const changeRequestAt = lookup('change-request', 'Change request not found', (id, db) => {
  const cr = db.changeRequests.get(id);
  const thing = cr && found(workspaceOf(db, cr.workspaceId), cr.authorId);
  return thing && { ...thing, requestBy: cr.authorId };
});
/**
 * A change request, whoever opened it: for what any editor may do to any
 * request, such as report a check on it.
 */
export const anyChangeRequestAt = lookup('change-request', 'Change request not found', (id, db) =>
  found(workspaceOf(db, db.changeRequests.get(id)?.workspaceId)),
);
export const versionAt = lookup('version', 'Version not found', (id, db) =>
  found(fileWorkspace(db, db.versions.get(id)?.fileId)),
);
export const commentAt = lookup('comment', 'Comment not found', (id, db) =>
  found(workspaceOf(db, db.changeRequests.get(db.comments.get(id)?.crId ?? 0)?.workspaceId)),
);
export const keyOutputAt = lookup('key-output', 'Key output not found', (id, db) =>
  found(fileWorkspace(db, db.keyOutputs.get(id)?.fileId)),
);
export const webhookAt = lookup('webhook', 'Webhook not found', (id, db) =>
  found(workspaceOf(db, db.webhooks.get(id)?.workspaceId)),
);
export const deliveryAt = lookup('delivery', 'Delivery not found', (id, db) =>
  found(workspaceOf(db, db.webhooks.get(db.deliveries.get(id)?.webhookId ?? 0)?.workspaceId)),
);
export const invitationAt = lookup('invitation', 'Invitation not found', (id, db) =>
  found(workspaceOf(db, db.invitations.get(id)?.workspaceId)),
);

/** The policy's view of a workspace, or of one draft or change request in it. */
export function resourceOf(thing: Found): Extract<Resource, { type: 'workspace' }> {
  return {
    type: 'workspace',
    id: thing.workspace.id,
    onlyOwnersMerge: thing.workspace.onlyOwnersMerge,
    ...(thing.authorId === undefined ? {} : { authorId: thing.authorId }),
    ...(thing.requestBy === undefined ? {} : { requestBy: thing.requestBy }),
  };
}

/**
 * The route layer's check for a workspace that a query names rather than the
 * path: the same 404 to someone outside it, and the same 403 otherwise.
 */
export function workspaceFor(
  db: Db,
  userId: string,
  action: WorkspaceAction,
  id: number,
): WorkspaceRow {
  const workspace = db.workspaces.get(id);
  const refusal = workspace
    ? decide(actorOf(db, userId), action, resourceOf({ workspace }))
    : { hidden: true, reason: '' };
  if (!workspace || refusal?.hidden) throw new HttpError('not_found', 'Workspace not found');
  if (refusal) throw new HttpError('forbidden', refusal.reason);
  return workspace;
}

export { actorOf };

/** Each thing a route's path points at; a 404, worded as the workflow words it, for one that is not there. */
export function findAll(t: Target, params: Record<string, unknown>, db: Db): Found[] {
  return t.params.map((name) => {
    const id = params[name];
    const thing = typeof id === 'number' ? t.find(id, db) : undefined;
    if (!thing) throw new HttpError('not_found', t.missing);
    return thing;
  });
}

/**
 * `access` on a page: your role in the workspace, what it lets you do there
 * (to this draft or change request, when the page is one), and why not the
 * rest, in the words the refusal itself uses: the page never works it out.
 */
export function accessTo(actor: Actor, thing: Found): WorkspaceAccess {
  const role = actor.roleIn(thing.workspace.id);
  // the guard has let only members this far
  if (!role) throw new HttpError('not_found', 'Workspace not found');
  const resource = resourceOf(thing);
  const actions: WorkspaceAction[] = [];
  const refusals: WorkspaceAccess['refusals'] = {};
  for (const action of Object.keys(WORKSPACE_ACTIONS) as WorkspaceAction[]) {
    const refusal = decide(actor, action, resource);
    if (refusal) refusals[action] = refusal.reason;
    else actions.push(action);
  }
  return { role, actions, refusals };
}
