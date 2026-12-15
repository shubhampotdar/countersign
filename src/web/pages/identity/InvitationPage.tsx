/**
 * An invitation link: who invited whom to which workspace. Accepting it makes the account (name
 * and password) when the address has none, or adds the account to the workspace when it has one,
 * which needs signing in as that address first.
 */
import { useEffect, useRef, type ReactElement } from 'react';
import { useLocation, useNavigate } from 'react-router-dom';
import type { Me } from '../../../shared/api/identity';
import {
  AcceptInvitationBody,
  acceptInvitation,
  lookUpInvitation,
  type InvitationLookup,
} from '../../../shared/api/invitations';
import { call } from '../../api/call';
import { WORKSPACE_ROLE } from '../../../shared/glossary';
import { ErrorState, Loading } from '../../components/states';
import { Time } from '../../components/ui';
import { FormFailure } from '../../identity/fields';
import { useCheckedForm } from '../../identity/form';
import { useIdentity } from '../../identity/IdentityProvider';
import { useSession } from '../../session';
import { AuthCard, AuthFrame } from '../../shell/AuthFrame';
import { AcceptForm, arrivedToJoin } from './AcceptForm';
import { forgetToken, useTokenLookup } from './useTokenLookup';
import { BusyButton } from '../../components/BusyButton';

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
  const { refreshBoot } = useSession();
  const navigate = useNavigate();
  const { pathname, state: arrival } = useLocation();
  const form = useCheckedForm(AcceptInvitationBody, { token }, async (body) => {
    const accepted = await call(acceptInvitation, { body });
    forgetToken(lookUpInvitation);
    // the workspace just joined is not in the list the app loaded at sign-in
    refreshBoot();
    navigate(`/w/${accepted.workspaceId}`, { replace: true });
    signedIn(accepted.me);
  });
  const sameAccount = me.email === invitation.email;
  // just signed in on this page to join: join once, without a second click
  const joinOnArrival = useRef(arrivedToJoin(arrival));
  useEffect(() => {
    if (!joinOnArrival.current) return;
    joinOnArrival.current = false;
    navigate(pathname, { replace: true, state: null });
    if (sameAccount) form.submit();
  });
  if (!sameAccount) {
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
      <BusyButton
        type="submit"
        className="btn primary lg"
        busy={form.busy}
        failed={form.failed}
        data-testid="join"
      >
        Join {invitation.workspace.name}
      </BusyButton>
    </form>
  );
}

/** The invitation a link stands for, looked up by its token. */
function Invitation({ frame: Frame }: { frame: typeof AuthFrame }): ReactElement {
  const { state } = useIdentity();
  const { token, lookup } = useTokenLookup(lookUpInvitation);
  if (lookup.status === 'loading') {
    return (
      <Frame title="Invitation">
        <Loading />
      </Frame>
    );
  }
  if (lookup.status === 'failed') {
    return (
      <Frame title="Invitation">
        <ErrorState error={lookup.error} />
      </Frame>
    );
  }
  if (lookup.status === 'gone') {
    return (
      <Frame
        title="This invitation no longer works"
        intro="It has been used, withdrawn, or has expired. Ask the person who invited you to send a new one."
      />
    );
  }
  const invitation = lookup.found;
  return (
    <Frame title={`Join ${invitation.workspace.name}`}>
      <Offer invitation={invitation} />
      {state.status === 'signed-in' ? (
        <JoinAsSignedIn token={token} invitation={invitation} me={state.me} />
      ) : (
        <AcceptForm token={token} invitation={invitation} />
      )}
    </Frame>
  );
}

export function InvitationPage(): ReactElement {
  const { state } = useIdentity();
  // the demo has no accounts to invite: nothing is looked up, the token is not even read
  if (state.status === 'demo') {
    return (
      <AuthCard
        title="Invitations are off in the demo"
        intro="Everyone in the demo is one of the sample people. Pick one from the menu at the top right."
      />
    );
  }
  // signed in, the page has the app's top bar above it; signed out, the frame of the sign-in pages
  return <Invitation frame={state.status === 'signed-in' ? AuthCard : AuthFrame} />;
}
