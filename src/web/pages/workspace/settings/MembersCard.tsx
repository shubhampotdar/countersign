/**
 * Who is in a workspace and in which role. Everyone in it can see this; an owner (`administer`)
 * can change a member's role or remove them. The server keeps at least one owner and says so when
 * a change would leave none.
 */
import { useState, type ReactElement } from 'react';
import { Users } from 'lucide-react';
import {
  changeMemberRole,
  listMembers,
  removeMember,
  type Member,
  type WorkspaceRole,
} from '../../../../shared/api/members';
import { call } from '../../../api/call';
import { useAction } from '../../../api/hooks';
import { usePages } from '../../../api/usePages';
import { ConfirmDialog } from '../../../components/ConfirmDialog';
import { ErrorState } from '../../../components/states';
import { Avatar } from '../../../components/ui';
import { useToast } from '../../../toast';
import { MoreButton } from './MoreButton';
import { ROLES, ROLE_WORDS } from './roles';

export function MembersCard({
  workspaceId,
  canChange,
}: {
  workspaceId: number;
  /** the page's access allows `administer` */
  canChange: boolean;
}): ReactElement {
  const toast = useToast();
  const members = usePages(listMembers, { params: { id: workspaceId } });
  const changing = useAction();
  const removing = useAction({ inDialog: true });
  const [leaving, setLeaving] = useState<Member | null>(null);

  const changeRole = (member: Member, role: WorkspaceRole): Promise<boolean> =>
    changing.run(async () => {
      await call(changeMemberRole, {
        params: { id: workspaceId, userId: member.user.id },
        body: { role },
      });
      toast('ok', `${member.user.name} is now ${ROLE_WORDS[role].toLowerCase()}`);
      members.reload();
    });
  const remove = (member: Member): Promise<boolean> =>
    removing.run(async () => {
      await call(removeMember, { params: { id: workspaceId, userId: member.user.id } });
      setLeaving(null);
      toast('ok', `${member.user.name} was removed from this workspace`);
      members.reload();
    });

  return (
    <div className="card" data-testid="members">
      <div className="card-h">
        <Users size={16} />
        <h3 className="grow">Members</h3>
      </div>
      {members.error && !members.items ? (
        <div className="card-b">
          <ErrorState error={members.error} onRetry={members.reload} />
        </div>
      ) : null}
      <div className="list">
        {members.items?.map((member) => (
          <div className="list-item" key={member.user.id}>
            <Avatar user={member.user} />
            <div className="grow" style={{ minWidth: 0 }}>
              <div className="bold">{member.user.name}</div>
              <div className="small muted">{member.user.email ?? member.user.title}</div>
            </div>
            {canChange ? (
              <>
                <select
                  className="select"
                  style={{ width: 130 }}
                  aria-label={`Role of ${member.user.name}`}
                  value={member.role}
                  disabled={changing.busy}
                  onChange={(e) => {
                    const role = ROLES.find((r) => r === e.target.value);
                    if (role) void changeRole(member, role);
                  }}
                >
                  {ROLES.map((role) => (
                    <option key={role} value={role}>
                      {ROLE_WORDS[role]}
                    </option>
                  ))}
                </select>
                <button
                  type="button"
                  className="btn sm ghost"
                  aria-label={`Remove ${member.user.name}`}
                  onClick={() => setLeaving(member)}
                >
                  Remove
                </button>
              </>
            ) : (
              <span className="tag">{ROLE_WORDS[member.role]}</span>
            )}
          </div>
        ))}
        <MoreButton more={members.more} busy={members.loadingMore} />
      </div>
      {leaving ? (
        <ConfirmDialog
          title={`Remove ${leaving.user.name}?`}
          confirmLabel="Remove"
          busy={removing.busy}
          failure={removing.failure}
          onConfirm={() => void remove(leaving)}
          onCancel={() => setLeaving(null)}
        >
          They lose access to this workspace. Their drafts, change requests and reviews stay.
        </ConfirmDialog>
      ) : null}
    </div>
  );
}
