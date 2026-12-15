/**
 * The people of the instance: make an account (its owner chooses a password from a link shown
 * here once), change someone's instance role, make a password reset link, or end all their
 * sessions and API tokens. The server keeps at least one administrator and says so. A role changes
 * only once confirmed; after a change to your own, who you are is read again, and an administrator
 * no longer leaves this page. Your own row offers neither a reset link nor "End access": each would
 * sign you out.
 */
import { useState, type ReactElement } from 'react';
import { useNavigate } from 'react-router-dom';
import { UserPlus } from 'lucide-react';
import { endUserAccess, listUsers, setUserRole, type AdminUser } from '../../../shared/api/admin';
import { InstanceRole, type Me } from '../../../shared/api/identity';
import { call } from '../../api/call';
import { useAction } from '../../api/hooks';
import { usePages } from '../../api/usePages';
import { ConfirmDialog } from '../../components/ConfirmDialog';
import { OneTimeSecret } from '../../components/OneTimeSecret';
import { ErrorState } from '../../components/states';
import { Avatar } from '../../components/ui';
import { plural } from '../../format';
import { useIdentity } from '../../identity/IdentityProvider';
import { useToast } from '../../toast';
import { MoreButton } from '../../components/MoreButton';
import { NewAccountForm } from './NewAccountForm';
import { ResetLinkDialog } from './ResetLinkDialog';

const ROLE_WORDS: Record<InstanceRole, string> = { admin: 'Administrator', member: 'Member' };

export function UsersSection({ me }: { me: Me }): ReactElement {
  const toast = useToast();
  const users = usePages(listUsers, {});
  const navigate = useNavigate();
  const { refresh } = useIdentity();
  const changing = useAction({ inDialog: true });
  const [moving, setMoving] = useState<{ user: AdminUser; role: InstanceRole } | null>(null);
  const ending = useAction({ inDialog: true });
  const [made, setMade] = useState<{ user: AdminUser; link: string } | null>(null);
  const [resetting, setResetting] = useState<AdminUser | null>(null);
  const [cutting, setCutting] = useState<AdminUser | null>(null);

  const changeRole = (user: AdminUser, role: InstanceRole): Promise<boolean> =>
    changing.run(async () => {
      await call(setUserRole, { params: { userId: user.id }, body: { role } });
      setMoving(null);
      const self = user.id === me.id;
      toast('ok', `${self ? 'You are' : `${user.name} is`} now ${ROLE_WORDS[role].toLowerCase()}`);
      if (!self) {
        users.reload();
        return;
      }
      await refresh();
      if (role !== 'admin') navigate('/');
    });
  const endAccess = (user: AdminUser): Promise<boolean> =>
    ending.run(async () => {
      const ended = await call(endUserAccess, { params: { userId: user.id } });
      setCutting(null);
      toast(
        'ok',
        `Ended ${plural(ended.sessions, 'session')} and ${plural(ended.tokens, 'API token')} of ${user.name}`,
      );
    });

  return (
    <div>
      <div className="card-h">
        <UserPlus size={16} />
        <h3 className="grow">Make an account</h3>
      </div>
      <NewAccountForm
        onMade={(result) => {
          setMade(result);
          users.reload();
        }}
      />
      {made ? (
        <div className="card-b">
          <OneTimeSecret
            label="Link to choose a password"
            value={made.link}
            note={`Pass this link on to ${made.user.name}: it is shown only now. With it they choose a password and sign in; it works once, for 24 hours.`}
          />
        </div>
      ) : null}
      {users.error && !users.items ? (
        <div className="card-b">
          <ErrorState error={users.error} onRetry={users.reload} />
        </div>
      ) : null}
      <div className="list" data-testid="users">
        {users.items?.map((user) => (
          <div className="list-item" key={user.id}>
            <Avatar user={user} />
            <div className="grow" style={{ minWidth: 0 }}>
              <div className="bold">{user.name}</div>
              <div className="small muted">
                {user.email ?? 'no email'} · {plural(user.workspaces, 'workspace')}
                {user.canSignIn ? '' : ' · has not chosen a password yet'}
              </div>
            </div>
            <select
              className="select"
              style={{ width: 150 }}
              aria-label={`Instance role of ${user.name}`}
              value={user.role}
              // busy, it keeps the focus and says so; a choice made meanwhile is ignored
              aria-busy={changing.busy || undefined}
              aria-disabled={changing.busy || undefined}
              onChange={(e) => {
                if (changing.busy) return;
                const role = InstanceRole.options.find((r) => r === e.target.value);
                if (role && role !== user.role) setMoving({ user, role });
              }}
            >
              {InstanceRole.options.map((role) => (
                <option key={role} value={role}>
                  {ROLE_WORDS[role]}
                </option>
              ))}
            </select>
            {user.id === me.id ? null : (
              <button
                type="button"
                className="btn sm ghost"
                aria-label={`Password reset link for ${user.name}`}
                onClick={() => setResetting(user)}
              >
                Reset link
              </button>
            )}
            {user.id === me.id ? null : (
              <button
                type="button"
                className="btn sm ghost"
                aria-label={`End access for ${user.name}`}
                onClick={() => setCutting(user)}
              >
                End access
              </button>
            )}
          </div>
        ))}
        <MoreButton more={users.more} busy={users.loadingMore} />
      </div>
      {resetting ? <ResetLinkDialog user={resetting} onClose={() => setResetting(null)} /> : null}
      {moving ? (
        <ConfirmDialog
          title={
            moving.user.id === me.id
              ? 'Change your instance role?'
              : `Change ${moving.user.name}’s instance role?`
          }
          confirmLabel="Change role"
          busy={changing.busy}
          failure={changing.failure}
          onConfirm={() => void changeRole(moving.user, moving.role)}
          onCancel={() => setMoving(null)}
        >
          {moving.user.id === me.id ? 'You go' : `${moving.user.name} goes`} from{' '}
          <b>{ROLE_WORDS[moving.user.role]}</b> to <b>{ROLE_WORDS[moving.role]}</b>.
          {moving.user.id === me.id && moving.role !== 'admin'
            ? ' You will no longer see this administration page.'
            : ''}
        </ConfirmDialog>
      ) : null}
      {cutting ? (
        <ConfirmDialog
          title={`End access for ${cutting.name}?`}
          confirmLabel="End access"
          busy={ending.busy}
          failure={ending.failure}
          onConfirm={() => void endAccess(cutting)}
          onCancel={() => setCutting(null)}
        >
          They are signed out of every browser and their API tokens stop working. Their account,
          memberships and work stay; they can sign in again with their password.
        </ConfirmDialog>
      ) : null}
    </div>
  );
}
