/**
 * Who is in a workspace and in which role. Everyone in it can see this; an owner (`administer`)
 * can change a member's role or remove them. The server keeps at least one owner and says so when
 * a change would leave none. A role changes only once confirmed (an arrow key on a closed select
 * would otherwise send one audited change per step), and a change to yourself loads the page's
 * access again, or leaves the workspace when you removed yourself.
 */
import { useState, type ReactElement } from 'react';
import { useNavigate } from 'react-router-dom';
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
import { useFocusAfterRemoval } from '../../../components/useFocusAfterRemoval';
import { useSession } from '../../../session';
import { useToast } from '../../../toast';
import { MoreButton } from '../../../components/MoreButton';
import { ROLES, ROLE_WORDS } from './roles';

export function MembersCard({
  workspaceId,
  canChange,
  onAccessChanged,
}: {
  workspaceId: number;
  /** the page's access allows `administer` */
  canChange: boolean;
  /** your own role changed: the page loads its access again */
  onAccessChanged: () => void;
}): ReactElement {
  const toast = useToast();
  const navigate = useNavigate();
  const { userId } = useSession();
  const { headingRef, removed } = useFocusAfterRemoval<HTMLHeadingElement>();
  const [moving, setMoving] = useState<{ member: Member; role: WorkspaceRole } | null>(null);
  const members = usePages(listMembers, { params: { id: workspaceId } });
  const changing = useAction({ inDialog: true });
  const removing = useAction({ inDialog: true });
  const [leaving, setLeaving] = useState<Member | null>(null);

  const changeRole = (member: Member, role: WorkspaceRole): Promise<boolean> =>
    changing.run(async () => {
      await call(changeMemberRole, {
        params: { id: workspaceId, userId: member.user.id },
        body: { role },
      });
      setMoving(null);
      const self = member.user.id === userId;
      toast(
        'ok',
        `${self ? 'You are' : `${member.user.name} is`} now ${ROLE_WORDS[role].toLowerCase()}`,
      );
      members.reload();
      if (self) onAccessChanged();
    });
  const remove = (member: Member): Promise<boolean> =>
    removing.run(async () => {
      await call(removeMember, { params: { id: workspaceId, userId: member.user.id } });
      setLeaving(null);
      if (member.user.id === userId) {
        toast('ok', 'You left this workspace');
        navigate('/');
        return;
      }
      toast('ok', `${member.user.name} was removed from this workspace`);
      removed();
      members.reload();
    });

  return (
    <div className="card" data-testid="members">
      <div className="card-h">
        <Users size={16} />
        <h3 className="grow" ref={headingRef} tabIndex={-1}>
          Members
        </h3>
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
                  // busy, it keeps the focus and says so; a choice made meanwhile is ignored
                  aria-busy={changing.busy || undefined}
                  aria-disabled={changing.busy || undefined}
                  onChange={(e) => {
                    if (changing.busy) return;
                    const role = ROLES.find((r) => r === e.target.value);
                    if (role && role !== member.role) setMoving({ member, role });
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
      {moving ? (
        <ConfirmDialog
          title={`Change ${moving.member.user.id === userId ? 'your role' : `${moving.member.user.name}’s role`}?`}
          confirmLabel="Change role"
          busy={changing.busy}
          failure={changing.failure}
          onConfirm={() => void changeRole(moving.member, moving.role)}
          onCancel={() => setMoving(null)}
        >
          {moving.member.user.id === userId ? 'You' : moving.member.user.name} go
          {moving.member.user.id === userId ? '' : 'es'} from{' '}
          <b>{ROLE_WORDS[moving.member.role]}</b> to <b>{ROLE_WORDS[moving.role]}</b> in this
          workspace.
          {moving.member.user.id === userId && moving.role !== 'owner'
            ? ' You will lose what only owners can do here, such as changing roles.'
            : ''}
        </ConfirmDialog>
      ) : null}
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
