/**
 * Asking for a password-reset link by email. The answer is the same whether or not the address
 * has an account, so the page never says which. Without email, an administrator makes the link.
 */
import { useState, type ReactElement } from 'react';
import { Link } from 'react-router-dom';
import { RequestPasswordResetBody, requestPasswordReset } from '../../../shared/api/identity';
import { call } from '../../api/call';
import { FormFailure, TextField } from '../../identity/fields';
import { useCheckedForm } from '../../identity/form';
import { useIdentity } from '../../identity/IdentityProvider';
import { AuthFrame } from '../../shell/AuthFrame';
import { BusyButton } from '../../components/BusyButton';

const BACK = (
  <p className="small">
    <Link to="/sign-in">Back to sign in</Link>
  </p>
);

export function ForgotPasswordPage(): ReactElement {
  const { state } = useIdentity();
  const [email, setEmail] = useState('');
  const [sentTo, setSentTo] = useState<string | null>(null);
  const form = useCheckedForm(RequestPasswordResetBody, { email }, async (body) => {
    await call(requestPasswordReset, { body });
    setSentTo(body.email);
  });
  const emailEnabled = 'instance' in state && state.instance.emailEnabled;
  if (!emailEnabled) {
    return (
      <AuthFrame
        title="Reset your password"
        intro="This server does not send email. Ask an administrator to make you a reset link; it lets you choose a new password."
      >
        {BACK}
      </AuthFrame>
    );
  }
  if (sentTo) {
    return (
      <AuthFrame
        title="Check your email"
        intro={`If ${sentTo} has an account, a link to choose a new password is on its way. It can be used once.`}
      >
        {BACK}
      </AuthFrame>
    );
  }
  return (
    <AuthFrame
      title="Reset your password"
      intro="Enter the email address you sign in with, and we will send you a link to choose a new password."
    >
      <form className="stack" onSubmit={form.onSubmit} noValidate>
        <FormFailure failure={form.failure} />
        <TextField
          label="Email"
          type="email"
          value={email}
          onChange={setEmail}
          error={form.errors.email}
          autoComplete="email"
          first
          testId="reset-email"
        />
        <BusyButton
          type="submit"
          className="btn primary lg"
          busy={form.busy}
          failed={form.failed}
          data-testid="reset-send"
        >
          Send link
        </BusyButton>
        {BACK}
      </form>
    </AuthFrame>
  );
}
