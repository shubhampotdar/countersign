/**
 * Who may do what (D8), as data plus one function, `can(actor, action,
 * resource)` (with `decide`, which says why not). Every route declares the action it performs and the thing it
 * acts on (src/server/api/access.ts); the route layer asks this module
 * before it reads the request's body. Nothing else decides access.
 *
 * - Instance roles: `admin`, `member`. Administrators manage people, the
 *   instance's settings and the audit log, and can make themselves an owner
 *   of any workspace (audited). Being an administrator is not, by itself,
 *   being a member of a workspace.
 * - Workspace roles: `owner`, `editor`, `reviewer`, `viewer`, each able to do
 *   what the one after it can and more.
 * - Someone who is not a member of a workspace is refused as if it did not
 *   exist (404), so nobody can learn which workspaces there are. A member
 *   whose role does not allow an action is told why (403).
 * - What an editor may do to their own draft or change request, only an
 *   owner may do to someone else's.
 * - Merging needs `merge`, on anyone's change request: editors and owners,
 *   or owners alone when the workspace says so. The merge rules (approvals,
 *   checks, no self-approval) are the workflow's, on top of this.
 */
import type { InstanceRole } from '../../shared/api/identity';
import type { WorkspaceAction, WorkspaceRole } from '../../shared/api/members';

/** Each workspace action and the roles that may do it (D8). */
export const WORKSPACE_ACTIONS: Readonly<Record<WorkspaceAction, readonly WorkspaceRole[]>> = {
  read: ['owner', 'editor', 'reviewer', 'viewer'],
  comment: ['owner', 'editor', 'reviewer'],
  review: ['owner', 'editor', 'reviewer'],
  contribute: ['owner', 'editor'],
  merge: ['owner', 'editor'],
  manage: ['owner'],
  administer: ['owner'],
};

/** When a workspace lets only its owners merge. */
const ONLY_OWNERS: readonly WorkspaceRole[] = ['owner'];

/** Actions on the instance rather than in a workspace. */
export type InstanceAction = 'create-workspace' | 'administer-instance';

export type Action = WorkspaceAction | InstanceAction;

/** The person asking. */
export interface Actor {
  id: string;
  role: InstanceRole;
  /** their role in a workspace; null when they are not a member */
  roleIn(workspaceId: number): WorkspaceRole | null;
}

/** What an action is done to. */
export type Resource =
  | { type: 'instance'; workspaceCreation: 'anyone' | 'admins' }
  | {
      type: 'workspace';
      id: number;
      onlyOwnersMerge: boolean;
      /**
       * who a draft or change request belongs to: `contribute` on someone
       * else's needs what `manage` needs; undefined for anything else
       */
      authorId?: string;
      /** for a change request, who opened it: nobody reviews their own */
      requestBy?: string;
    };

/** Nobody reviews their own change request, whatever their role. */
export const OWN_REVIEW = 'You cannot approve or request changes on your own change request.';

/** Why `can` said no: `hidden` is a 404, as if the thing were not there; otherwise a 403. */
export interface Refusal {
  hidden: boolean;
  reason: string;
}

const DOING: Record<WorkspaceAction, string> = {
  read: 'see this',
  comment: 'comment',
  review: 'review change requests',
  contribute: 'change files, drafts and change requests',
  merge: 'merge',
  manage: 'do this',
  administer: 'change the settings and members of this workspace',
};

const ARTICLE: Record<WorkspaceRole, string> = {
  owner: 'an owner',
  editor: 'an editor',
  reviewer: 'a reviewer',
  viewer: 'a viewer',
};

/** The roles that may do `action` in a workspace. */
export function rolesFor(
  action: WorkspaceAction,
  resource: Extract<Resource, { type: 'workspace' }>,
  actorId: string,
): readonly WorkspaceRole[] {
  if (action === 'merge' && resource.onlyOwnersMerge) return ONLY_OWNERS;
  if (action === 'contribute' && resource.authorId !== undefined && resource.authorId !== actorId)
    return WORKSPACE_ACTIONS.manage;
  return WORKSPACE_ACTIONS[action];
}

function refuseInWorkspace(
  role: WorkspaceRole,
  action: WorkspaceAction,
  resource: Extract<Resource, { type: 'workspace' }>,
  actorId: string,
): string {
  const as = `You are ${ARTICLE[role]} in this workspace`;
  if (action === 'merge' && resource.onlyOwnersMerge)
    return `${as}; only its owners can merge here.`;
  // the role first: a viewer cannot change any draft, so whose this one is does not come into it
  if (
    action === 'contribute' &&
    resource.authorId !== undefined &&
    resource.authorId !== actorId &&
    WORKSPACE_ACTIONS.contribute.includes(role)
  )
    return `${as}; only its owners can change someone else’s draft or change request.`;
  const allowed = WORKSPACE_ACTIONS[action].map((r) => `${r}s`);
  const who =
    allowed.length === 1 ? allowed[0] : `${allowed.slice(0, -1).join(', ')} and ${allowed.at(-1)}`;
  return `${as}; only ${who} can ${DOING[action]}.`;
}

/** Whether `actor` may do `action` to `resource`. */
export function can(actor: Actor, action: Action, resource: Resource): boolean {
  return decide(actor, action, resource) === null;
}

/**
 * Null when `actor` may do `action` to `resource`, or why not: the one
 * place access is decided; `can` is its yes or no.
 */
export function decide(actor: Actor, action: Action, resource: Resource): Refusal | null {
  if (resource.type === 'instance') {
    if (actor.role === 'admin') return null;
    if (action === 'create-workspace' && resource.workspaceCreation === 'anyone') return null;
    return {
      hidden: false,
      reason:
        action === 'create-workspace'
          ? 'Only an administrator can create a workspace on this instance.'
          : 'Only an administrator can do this.',
    };
  }
  if (action === 'create-workspace' || action === 'administer-instance')
    throw new Error(`${action} is not done in a workspace`);
  const role = actor.roleIn(resource.id);
  if (!role) return { hidden: true, reason: 'not a member' };
  if (!rolesFor(action, resource, actor.id).includes(role))
    return { hidden: false, reason: refuseInWorkspace(role, action, resource, actor.id) };
  if (action === 'review' && resource.requestBy === actor.id)
    return { hidden: false, reason: OWN_REVIEW };
  return null;
}

/** The workspace actions `actor` may do in a workspace, or on one draft or change request in it. */
export function allowedActions(
  actor: Actor,
  resource: Extract<Resource, { type: 'workspace' }>,
): WorkspaceAction[] {
  return (Object.keys(WORKSPACE_ACTIONS) as WorkspaceAction[]).filter((action) =>
    can(actor, action, resource),
  );
}
