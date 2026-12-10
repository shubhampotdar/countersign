/**
 * What the signed-in person may do in a workspace, read from the page's `access.actions` (the
 * server works them out per page: on a draft or change request, `contribute` is there only when
 * it is yours or you may manage), and never from the role's name. The role is only named in the
 * words that say why something is not offered.
 */
import type { WorkspaceAccess, WorkspaceAction, WorkspaceRole } from '../shared/api/members';

export function can(access: WorkspaceAccess, action: WorkspaceAction): boolean {
  return access.actions.includes(action);
}

/** The actions of `wanted` that this page's access does not include, in the order given. */
export function missing(
  access: WorkspaceAccess,
  wanted: readonly WorkspaceAction[],
): WorkspaceAction[] {
  return wanted.filter((action) => !can(access, action));
}

const ARTICLE: Record<WorkspaceRole, string> = {
  owner: 'an owner',
  editor: 'an editor',
  reviewer: 'a reviewer',
  viewer: 'a viewer',
};

/** "a viewer", for the sentences that say why. */
export function roleWithArticle(role: WorkspaceRole): string {
  return ARTICLE[role];
}

/** What each action lets someone do, as the end of "…so you cannot ___". */
export const DOING: Record<WorkspaceAction, string> = {
  read: 'see this workspace',
  comment: 'comment',
  review: 'review change requests',
  contribute: 'change files, drafts and change requests',
  merge: 'merge',
  manage: 'lock versions or choose key outputs',
  administer: 'change the settings and members of this workspace',
};

/** Why the merge button is not offered, or null when it is. */
export function mergeRefusal(
  access: WorkspaceAccess,
  workspace: { onlyOwnersMerge: boolean },
): string | null {
  if (can(access, 'merge')) return null;
  const role = ARTICLE[access.role];
  if (workspace.onlyOwnersMerge)
    return `Only owners can merge in this workspace, and you are ${role}.`;
  return `You are ${role} in this workspace, which does not let you merge.`;
}
