/** Choosing a new password from a reset link; doing so signs in, and ends every other session. */
import { useState, type ReactElement } from 'react';
import { Link, useNavigate } from 'react-router-dom';
import { MIN_PASSWORD_LENGTH } from '../../../shared/api/common';
import {
  CompletePasswordResetBody,
  completePasswordReset,
  lookUpPasswordReset,
} from '../../../shared/api/identity';
import { call } from '../../api/call';
import { ErrorState, Loading } from '../../components/states';
import { FormFailure, PasswordField, TextField } from '../../identity/fields';
import { useCheckedForm } from '../../identity/form';
import { useIdentity } from '../../identity/IdentityProvider';
import { AuthFrame } from '../../shell/AuthFrame';
import { forgetToken, useTokenLookup } from './useTokenLookup';
import { BusyButton } from '../../components/BusyButton';

function NewPasswordForm({ token, email }: { token: string; email: string }): ReactElement {
  const { signedIn } = useIdentity();
  const navigate = useNavigate();
  const [password, setPassword] = useState('');
  const form = useCheckedForm(CompletePasswordResetBody, { token, password }, async (body) => {
    const me = await call(completePasswordReset, { body });
    forgetToken(lookUpPasswordReset);
    navigate('/', { replace: true });
    signedIn(me);
  });
  return (
    <form className="stack" onSubmit={form.onSubmit} noValidate>
      <FormFailure failure={form.failure} />
      {/* lets a password manager store the new password against the right account */}
      <TextField
        label="Email"
        type="email"
        value={email}
        onChange={() => undefined}
        autoComplete="username"
        readOnly
      />
      <PasswordField
        label="New password"
        value={password}
        onChange={setPassword}
        error={form.errors.password}
        hint={`At least ${MIN_PASSWORD_LENGTH} characters. You will be signed out everywhere else.`}
        autoComplete="new-password"
        first
        testId="new-password"
      />
      <BusyButton
        type="submit"
        className="btn primary lg"
        busy={form.busy}
        failed={form.failed}
        data-testid="new-password-save"
      >
        Save password and sign in
      </BusyButton>
    </form>
  );
}

export function ResetPasswordPage(): ReactElement {
  const { token, lookup } = useTokenLookup(lookUpPasswordReset);
  if (lookup.status === 'loading')
    return (
      <AuthFrame title="Choose a new password">
        <Loading />
      </AuthFrame>
    );
  if (lookup.status === 'failed') {
    return (
      <AuthFrame title="Choose a new password">
        <ErrorState error={lookup.error} />
      </AuthFrame>
    );
  }
  if (lookup.status === 'gone') {
    return (
      <AuthFrame
        title="This link no longer works"
        intro="A reset link works once, for a limited time. Ask for a new one."
      >
        <p className="small">
          <Link to="/forgot-password">Reset your password</Link>
        </p>
      </AuthFrame>
    );
  }
  return (
    <AuthFrame title="Choose a new password">
      <NewPasswordForm token={token} email={lookup.found.email} />
    </AuthFrame>
  );
}
