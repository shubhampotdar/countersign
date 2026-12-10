/** Signing in with an email address and password. */
import { useState, type ReactElement } from 'react';
import { Link, useLocation, useNavigate } from 'react-router-dom';
import { SignInBody, signIn } from '../../../shared/api/identity';
import { call } from '../../api/call';
import { FormFailure, PasswordField, TextField } from '../../identity/fields';
import { useCheckedForm } from '../../identity/form';
import { useIdentity } from '../../identity/IdentityProvider';
import { nextPath } from '../../identity/next';
import { AuthFrame } from '../../shell/AuthFrame';

export function SignInPage(): ReactElement {
  const { signedIn } = useIdentity();
  const navigate = useNavigate();
  const { search } = useLocation();
  const [email, setEmail] = useState('');
  const [password, setPassword] = useState('');
  const form = useCheckedForm(SignInBody, { email, password }, async (body) => {
    const me = await call(signIn, { body });
    navigate(nextPath(search), { replace: true });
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
        <button
          type="submit"
          className="btn primary lg"
          disabled={form.busy}
          data-testid="sign-in-submit"
        >
          Sign in
        </button>
        <p className="small">
          <Link to="/forgot-password">Forgot your password?</Link>
        </p>
      </form>
    </AuthFrame>
  );
}
