/**
 * Accepting an invitation without being signed in: choose a name and password for a new account,
 * or, when the address has an account, sign in to it. Either way the person lands in the
 * workspace, signed in. Signing in is taken as done the moment it succeeds; joining then happens
 * on the signed-in page, so if it fails the person sees why while signed in, as they are.
 */
import { useState, type ReactElement } from 'react';
import { useLocation, useNavigate } from 'react-router-dom';
import { MIN_PASSWORD_LENGTH } from '../../../shared/api/common';
import { SignInBody, signIn } from '../../../shared/api/identity';
import { call } from '../../api/call';
import {
  AcceptInvitationBody,
  acceptInvitation,
  lookUpInvitation,
  type InvitationAccepted,
  type InvitationLookup,
} from '../../../shared/api/invitations';
import { FormFailure, PasswordField, TextField } from '../../identity/fields';
import { useCheckedForm } from '../../identity/form';
import { useIdentity } from '../../identity/IdentityProvider';
import { forgetToken } from './useTokenLookup';
import { BusyButton } from '../../components/BusyButton';

/** What the invitation page is told after signing in: accept the invitation straight away. */
export const JOIN_ON_ARRIVAL = { join: true } as const;

export function arrivedToJoin(state: unknown): boolean {
  return typeof state === 'object' && state !== null && 'join' in state && state.join === true;
}

/** A new account needs both, though accepting with an existing account needs neither. */
const NewAccountBody = AcceptInvitationBody.required({ name: true, password: true });

function useAccepted(): (accepted: InvitationAccepted) => void {
  const { signedIn } = useIdentity();
  const navigate = useNavigate();
  return (accepted) => {
    forgetToken(lookUpInvitation);
    navigate(`/w/${accepted.workspaceId}`, { replace: true });
    signedIn(accepted.me);
  };
}

function NewAccountForm({ token, email }: { token: string; email: string }): ReactElement {
  const accepted = useAccepted();
  const [name, setName] = useState('');
  const [password, setPassword] = useState('');
  const form = useCheckedForm(NewAccountBody, { token, name, password }, async (body) => {
    accepted(await call(acceptInvitation, { body }));
  });
  return (
    <form className="stack" onSubmit={form.onSubmit} noValidate>
      <FormFailure failure={form.failure} />
      <TextField
        label="Email"
        type="email"
        value={email}
        onChange={() => undefined}
        autoComplete="username"
        readOnly
      />
      <TextField
        label="Your name"
        value={name}
        onChange={setName}
        error={form.errors.name}
        autoComplete="name"
        first
        testId="accept-name"
      />
      <PasswordField
        label="Choose a password"
        value={password}
        onChange={setPassword}
        error={form.errors.password}
        hint={`At least ${MIN_PASSWORD_LENGTH} characters.`}
        autoComplete="new-password"
        testId="accept-password"
      />
      <BusyButton
        type="submit"
        className="btn primary lg"
        busy={form.busy}
        failed={form.failed}
        data-testid="accept"
      >
        Create account and join
      </BusyButton>
    </form>
  );
}

function ExistingAccountForm({ email }: { email: string }): ReactElement {
  const { signedIn } = useIdentity();
  const navigate = useNavigate();
  const { pathname } = useLocation();
  const [password, setPassword] = useState('');
  const form = useCheckedForm(SignInBody, { email, password }, async (body) => {
    const me = await call(signIn, { body });
    navigate(pathname, { replace: true, state: JOIN_ON_ARRIVAL });
    signedIn(me);
  });
  return (
    <form className="stack" onSubmit={form.onSubmit} noValidate>
      <p className="small muted">{email} already has an account. Sign in to it to join.</p>
      <FormFailure failure={form.failure} />
      <TextField
        label="Email"
        type="email"
        value={email}
        onChange={() => undefined}
        autoComplete="username"
        readOnly
      />
      <PasswordField
        label="Password"
        value={password}
        onChange={setPassword}
        error={form.errors.password}
        autoComplete="current-password"
        first
        testId="accept-password"
      />
      <BusyButton
        type="submit"
        className="btn primary lg"
        busy={form.busy}
        failed={form.failed}
        data-testid="accept"
      >
        Sign in and join
      </BusyButton>
    </form>
  );
}

export function AcceptForm({
  token,
  invitation,
}: {
  token: string;
  invitation: InvitationLookup;
}): ReactElement {
  return invitation.accountExists ? (
    <ExistingAccountForm email={invitation.email} />
  ) : (
    <NewAccountForm token={token} email={invitation.email} />
  );
}
