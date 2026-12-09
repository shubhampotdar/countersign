/**
 * Accepting an invitation without being signed in: choose a name and password for a new account,
 * or, when the address has an account, sign in to it. Either way the person lands in the
 * workspace, signed in.
 */
import { useState, type ReactElement } from 'react';
import { useNavigate } from 'react-router-dom';
import { MIN_PASSWORD_LENGTH } from '../../../shared/api/common';
import { SignInBody } from '../../../shared/api/identity';
import {
  AcceptInvitationBody,
  type InvitationAccepted,
  type InvitationLookup,
} from '../../../shared/api/invitations';
import { FormFailure, PasswordField, TextField } from '../../identity/fields';
import { post, useCheckedForm } from '../../identity/form';
import { useIdentity } from '../../identity/IdentityProvider';

/** A new account needs both, though accepting with an existing account needs neither. */
const NewAccountBody = AcceptInvitationBody.required({ name: true, password: true });

function useAccepted(): (accepted: InvitationAccepted) => void {
  const { signedIn } = useIdentity();
  const navigate = useNavigate();
  return (accepted) => {
    navigate(`/w/${accepted.workspaceId}`, { replace: true });
    signedIn(accepted.me);
  };
}

function NewAccountForm({ token, email }: { token: string; email: string }): ReactElement {
  const accepted = useAccepted();
  const [name, setName] = useState('');
  const [password, setPassword] = useState('');
  const form = useCheckedForm(NewAccountBody, { token, name, password }, async (body) => {
    accepted(await post<InvitationAccepted>('/invitations/accept', body));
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
      <button type="submit" className="btn primary lg" disabled={form.busy} data-testid="accept">
        Create account and join
      </button>
    </form>
  );
}

function ExistingAccountForm({ token, email }: { token: string; email: string }): ReactElement {
  const accepted = useAccepted();
  const [password, setPassword] = useState('');
  const form = useCheckedForm(SignInBody, { email, password }, async (body) => {
    await post('/auth/sign-in', body);
    accepted(await post<InvitationAccepted>('/invitations/accept', { token }));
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
      <button type="submit" className="btn primary lg" disabled={form.busy} data-testid="accept">
        Sign in and join
      </button>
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
    <ExistingAccountForm token={token} email={invitation.email} />
  ) : (
    <NewAccountForm token={token} email={invitation.email} />
  );
}
