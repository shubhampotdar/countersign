/**
 * One line at the top of a page saying what the person's role does not let them do here. The
 * controls for those actions are left out of the page, so this is where the reason is given.
 */
import type { ReactElement } from 'react';
import { Lock } from 'lucide-react';
import type { WorkspaceAccess, WorkspaceAction } from '../../shared/api/members';
import { DOING, missing, roleWithArticle } from '../access';

/** "a, b or c" */
function orList(items: string[]): string {
  return items.length < 2 ? items.join('') : `${items.slice(0, -1).join(', ')} or ${items.at(-1)}`;
}

export function RoleNote({
  access,
  relevant,
}: {
  access: WorkspaceAccess;
  /** the actions this page offers controls for */
  relevant: readonly WorkspaceAction[];
}): ReactElement | null {
  const cannot = missing(access, relevant);
  if (!cannot.length) return null;
  return (
    <p className="role-note small" data-testid="role-note">
      <Lock size={13} aria-hidden />
      {`You are ${roleWithArticle(access.role)} in this workspace, so you cannot ${orList(cannot.map((a) => DOING[a]))} here.`}
    </p>
  );
}
