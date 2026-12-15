/**
 * Inviting people to a workspace, for its owners (`administer`): an email address and a role.
 * When the instance cannot send email the server returns the link instead, shown here once to
 * pass on. Open invitations are listed, to withdraw one sent by mistake.
 */
import { useState, type ReactElement } from 'react';
import { MailPlus } from 'lucide-react';
import {
  CreateInvitationBody,
  createInvitation,
  listInvitations,
  revokeInvitation,
  type Invitation,
} from '../../../../shared/api/invitations';
import type { WorkspaceRole } from '../../../../shared/api/members';
import { call } from '../../../api/call';
import { useAction } from '../../../api/hooks';
import { usePages } from '../../../api/usePages';
import { OneTimeSecret } from '../../../components/OneTimeSecret';
import { ErrorState } from '../../../components/states';
import { Time } from '../../../components/ui';
import { FormFailure, TextField } from '../../../identity/fields';
import { useCheckedForm } from '../../../identity/form';
import { useToast } from '../../../toast';
import { MoreButton } from '../../../components/MoreButton';
import { useFocusAfterRemoval } from '../../../components/useFocusAfterRemoval';
import { ROLES, ROLE_WORDS } from './roles';
import { BusyButton } from '../../../components/BusyButton';

export function InvitationsCard({ workspaceId }: { workspaceId: number }): ReactElement {
  const toast = useToast();
  const invitations = usePages(listInvitations, { params: { id: workspaceId } });
  const [email, setEmail] = useState('');
  const [role, setRole] = useState<WorkspaceRole>('editor');
  const [link, setLink] = useState<string | null>(null);
  const withdrawing = useAction();
  const { headingRef, removed } = useFocusAfterRemoval<HTMLHeadingElement>();

  const form = useCheckedForm(CreateInvitationBody, { email, role }, async (body) => {
    const created = await call(createInvitation, { params: { id: workspaceId }, body });
    setEmail('');
    setLink(created.link);
    if (!created.link) toast('ok', `Invitation emailed to ${created.invitation.email}`);
    invitations.reload();
  });
  const withdraw = (invitation: Invitation): Promise<boolean> =>
    withdrawing.run(async () => {
      await call(revokeInvitation, { params: { id: invitation.id } });
      toast('ok', `Invitation to ${invitation.email} withdrawn`);
      removed();
      invitations.reload();
    });

  return (
    <div className="card" data-testid="invitations">
      <div className="card-h">
        <MailPlus size={16} />
        <h3 className="grow" ref={headingRef} tabIndex={-1}>
          Invitations
        </h3>
      </div>
      <form
        className="card-b col"
        style={{ gap: 12, maxWidth: 560 }}
        onSubmit={form.onSubmit}
        noValidate
      >
        <div className="row" style={{ alignItems: 'flex-end', flexWrap: 'wrap' }}>
          <div className="grow">
            <TextField
              label="Email"
              testId="invite-email"
              type="email"
              value={email}
              onChange={setEmail}
              error={form.errors.email}
              autoComplete="off"
            />
          </div>
          <label className="field">
            Role
            <select
              className="select"
              value={role}
              onChange={(e) => setRole(ROLES.find((r) => r === e.target.value) ?? 'editor')}
            >
              {ROLES.map((r) => (
                <option key={r} value={r}>
                  {ROLE_WORDS[r]}
                </option>
              ))}
            </select>
          </label>
          <BusyButton type="submit" className="btn primary" busy={form.busy} failed={form.failed}>
            {form.busy ? 'Inviting…' : 'Invite'}
          </BusyButton>
        </div>
        <FormFailure failure={form.failure} />
        {link ? (
          <OneTimeSecret
            label="Invitation link"
            value={link}
            note="This instance does not send email. Pass this link on to the person you invited: it is shown only now, works once, and expires in seven days."
          />
        ) : null}
      </form>
      {invitations.error && !invitations.items ? (
        <div className="card-b">
          <ErrorState error={invitations.error} onRetry={invitations.reload} />
        </div>
      ) : null}
      <div className="list">
        {invitations.items?.length === 0 ? (
          <div className="list-item small muted">No open invitations.</div>
        ) : null}
        {invitations.items?.map((invitation) => (
          <div className="list-item" key={invitation.id}>
            <div className="grow" style={{ minWidth: 0 }}>
              <div className="bold">{invitation.email}</div>
              <div className="small muted">
                {ROLE_WORDS[invitation.role]} ·{' '}
                {invitation.status === 'expired' ? 'expired' : 'expires'}{' '}
                <Time iso={invitation.expiresAt} />
              </div>
            </div>
            <BusyButton
              type="button"
              className="btn sm ghost"
              busy={withdrawing.busy}
              failed={withdrawing.failed}
              aria-label={`Withdraw the invitation to ${invitation.email}`}
              onClick={() => void withdraw(invitation)}
            >
              Withdraw
            </BusyButton>
          </div>
        ))}
        <MoreButton more={invitations.more} busy={invitations.loadingMore} />
      </div>
    </div>
  );
}
