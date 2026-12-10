/**
 * What the signed-in person may do in a workspace, and why not, read from the page's `access`:
 * the server decides both per page (policy.ts, the same decision its routes make), so on a draft
 * or change request `contribute` is there only when it is yours or you may manage, and the reason
 * is the server's own sentence. The web never works either out from the role's name.
 */
import type { WorkspaceAccess, WorkspaceAction } from '../shared/api/members';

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

/** Said when a page's access leaves an action out without a reason (none is expected). */
const NO_REASON = 'You cannot do this here.';

/** Why `action` is not offered here, in the server's words; null when it is. */
export function refusal(access: WorkspaceAccess, action: WorkspaceAction): string | null {
  if (can(access, action)) return null;
  return access.refusals[action] ?? NO_REASON;
}
