/**
 * An invitation link: who invited whom to which workspace. Accepting it makes the account (name
 * and password) when the address has none, or adds the account to the workspace when it has one,
 * which needs signing in as that address first.
 */
import type { ReactElement } from 'react';
import { useNavigate } from 'react-router-dom';
import type { Me } from '../../../shared/api/identity';
import {
  AcceptInvitationBody,
  type InvitationAccepted,
  type InvitationLookup,
} from '../../../shared/api/invitations';
import { WORKSPACE_ROLE } from '../../../shared/glossary';
import { ErrorState, Loading } from '../../components/states';
import { Time } from '../../components/ui';
import { FormFailure } from '../../identity/fields';
import { post, useCheckedForm } from '../../identity/form';
import { useIdentity } from '../../identity/IdentityProvider';
import { AuthFrame } from '../../shell/AuthFrame';
import { AcceptForm } from './AcceptForm';
import { useTokenLookup } from './useTokenLookup';

function Offer({ invitation }: { invitation: InvitationLookup }): ReactElement {
  const role = WORKSPACE_ROLE[invitation.role];
  return (
    <p className="auth-intro" data-testid="invitation-offer">
      {invitation.invitedBy.name} invited <span className="bold">{invitation.email}</span> to{' '}
      <span className="bold">{invitation.workspace.name}</span> as {role.aName}, who can {role.can}.{' '}
      <span className="muted">
        The invitation ends <Time iso={invitation.expiresAt} />.
      </span>
    </p>
  );
}

/** Signed in already: join as this account, or say why this account cannot. */
function JoinAsSignedIn({
  token,
  invitation,
  me,
}: {
  token: string;
  invitation: InvitationLookup;
  me: Me;
}): ReactElement {
  const { signedIn, signOut } = useIdentity();
  const navigate = useNavigate();
  const form = useCheckedForm(AcceptInvitationBody, { token }, async (body) => {
    const accepted = await post<InvitationAccepted>('/invitations/accept', body);
    navigate(`/w/${accepted.workspaceId}`, { replace: true });
    signedIn(accepted.me);
  });
  if (me.email !== invitation.email) {
    return (
      <div className="stack">
        <p>
          You are signed in as {me.email}. Sign out, then open this link again to accept it as{' '}
          {invitation.email}.
        </p>
        <button type="button" className="btn lg" onClick={() => void signOut()}>
          Sign out
        </button>
      </div>
    );
  }
  return (
    <form className="stack" onSubmit={form.onSubmit} noValidate>
      <FormFailure failure={form.failure} />
      <button type="submit" className="btn primary lg" disabled={form.busy} data-testid="join">
        Join {invitation.workspace.name}
      </button>
    </form>
  );
}

export function InvitationPage(): ReactElement {
  const { state } = useIdentity();
  const { token, lookup } = useTokenLookup<InvitationLookup>('/invitations/lookup');
  if (state.status === 'demo') {
    return (
      <AuthFrame
        title="Invitations are off in the demo"
        intro="Everyone in the demo is one of the sample people. Pick one from the menu at the top right."
      />
    );
  }
  if (lookup.status === 'loading') {
    return (
      <AuthFrame title="Invitation">
        <Loading />
      </AuthFrame>
    );
  }
  if (lookup.status === 'failed') {
    return (
      <AuthFrame title="Invitation">
        <ErrorState error={lookup.error} />
      </AuthFrame>
    );
  }
  if (lookup.status === 'gone') {
    return (
      <AuthFrame
        title="This invitation no longer works"
        intro="It has been used, withdrawn, or has expired. Ask the person who invited you to send a new one."
      />
    );
  }
  const invitation = lookup.found;
  return (
    <AuthFrame title={`Join ${invitation.workspace.name}`}>
      <Offer invitation={invitation} />
      {state.status === 'signed-in' ? (
        <JoinAsSignedIn token={token} invitation={invitation} me={state.me} />
      ) : (
        <AcceptForm token={token} invitation={invitation} />
      )}
    </AuthFrame>
  );
}
