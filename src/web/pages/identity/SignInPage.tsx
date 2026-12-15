/** Signing in with an email address and password. */
import { useState, type ReactElement } from 'react';
import { Link } from 'react-router-dom';
import { SignInBody, signIn } from '../../../shared/api/identity';
import { call } from '../../api/call';
import { FormFailure, PasswordField, TextField } from '../../identity/fields';
import { useCheckedForm } from '../../identity/form';
import { useIdentity } from '../../identity/IdentityProvider';
import { AuthFrame } from '../../shell/AuthFrame';
import { BusyButton } from '../../components/BusyButton';

export function SignInPage(): ReactElement {
  const { signedIn } = useIdentity();
  const [email, setEmail] = useState('');
  const [password, setPassword] = useState('');
  const form = useCheckedForm(SignInBody, { email, password }, async (body) => {
    const me = await call(signIn, { body });
    // on to the page asked for, or home with why (OnToNext, IdentityRoutes.tsx, as the sign-in
    // page becomes a signed-in person's): the notice goes with the page, since toasts belong to
    // the person signed out a moment ago
    signedIn(me);
  });
  return (
    <AuthFrame title="Sign in">
      <form className="stack" onSubmit={form.onSubmit} noValidate>
        <FormFailure failure={form.failure} />
        <TextField
          label="Email"
          type="email"
          value={email}
          onChange={setEmail}
          error={form.errors.email}
          autoComplete="username"
          first
          testId="sign-in-email"
        />
        <PasswordField
          label="Password"
          value={password}
          onChange={setPassword}
          error={form.errors.password}
          autoComplete="current-password"
          testId="sign-in-password"
        />
        <BusyButton
          type="submit"
          className="btn primary lg"
          busy={form.busy}
          failed={form.failed}
          data-testid="sign-in-submit"
        >
          Sign in
        </BusyButton>
        <p className="small">
          <Link to="/forgot-password">Forgot your password?</Link>
        </p>
      </form>
    </AuthFrame>
  );
}
