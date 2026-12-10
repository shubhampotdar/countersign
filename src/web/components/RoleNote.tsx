/**
 * One line at the top of a page saying what the person may not do here, and why, in the
 * server's words. The controls for those actions are left out of the page, so this is where the
 * reason is given.
 */
import type { ReactElement } from 'react';
import { Lock } from 'lucide-react';
import type { WorkspaceAccess, WorkspaceAction } from '../../shared/api/members';
import { refusal } from '../access';

export function RoleNote({
  access,
  relevant,
}: {
  access: WorkspaceAccess;
  /** the actions this page offers controls for */
  relevant: readonly WorkspaceAction[];
}): ReactElement | null {
  // one reason may refuse several actions: each sentence is said once
  const reasons = [
    ...new Set(relevant.map((action) => refusal(access, action)).filter((r) => r !== null)),
  ];
  if (!reasons.length) return null;
  return (
    <p className="role-note small" data-testid="role-note">
      <Lock size={13} aria-hidden />
      <span>{reasons.join(' ')}</span>
    </p>
  );
}
