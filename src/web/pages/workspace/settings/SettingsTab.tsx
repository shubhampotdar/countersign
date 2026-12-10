/**
 * A workspace's settings tab: the rules for merging, its members, and (for its owners) the
 * invitations and webhooks. Every control is offered only when the page's access allows `administer`.
 */
import type { ReactElement } from 'react';
import type { WorkspaceAccess } from '../../../../shared/api/members';
import type { WorkspaceRecord } from '../../../../shared/api/records';
import { can } from '../../../access';
import { RoleNote } from '../../../components/RoleNote';
import { RulesCard } from '../RulesCard';
import { InvitationsCard } from './InvitationsCard';
import { MembersCard } from './MembersCard';
import { WebhooksCard } from './WebhooksCard';

export function SettingsTab({
  workspace,
  access,
  onSaved,
}: {
  workspace: WorkspaceRecord;
  access: WorkspaceAccess;
  onSaved: () => void;
}): ReactElement {
  const administers = can(access, 'administer');
  return (
    <div className="col gap-lg">
      <RoleNote access={access} relevant={['administer']} />
      <RulesCard workspace={workspace} editable={administers} onSaved={onSaved} />
      <MembersCard workspaceId={workspace.id} canChange={administers} onAccessChanged={onSaved} />
      {administers ? <InvitationsCard workspaceId={workspace.id} /> : null}
      {administers ? <WebhooksCard workspaceId={workspace.id} /> : null}
    </div>
  );
}
