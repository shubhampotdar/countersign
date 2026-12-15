/**
 * A fresh install's first page: the person setting it up becomes its administrator. If someone
 * else finished setup while this page was open, the server refuses (409) and the app asks the
 * server again what it is, which sends the person to sign in, told why.
 */
import { useState, type ReactElement } from 'react';
import { useNavigate } from 'react-router-dom';
import { MIN_PASSWORD_LENGTH } from '../../../shared/api/common';
import { type Me, SetupBody, setup } from '../../../shared/api/identity';
import { call } from '../../api/call';
import { toApiError } from '../../api/client';
import { APP_NAME } from '../../../shared/glossary';
import { FormFailure, PasswordField, TextField } from '../../identity/fields';
import { useCheckedForm } from '../../identity/form';
import { useIdentity } from '../../identity/IdentityProvider';
import { AuthFrame } from '../../shell/AuthFrame';
import { useToast } from '../../toast';
import { BusyButton } from '../../components/BusyButton';

export function SetupPage(): ReactElement {
  const { signedIn, retry } = useIdentity();
  const toast = useToast();
  const navigate = useNavigate();
  const [name, setName] = useState('');
  const [email, setEmail] = useState('');
  const [password, setPassword] = useState('');
  const form = useCheckedForm(SetupBody, { name, email, password }, async (body) => {
    let me: Me;
    try {
      me = await call(setup, { body });
    } catch (e) {
      const error = toApiError(e);
      if (error.status !== 409) throw error;
      toast('info', error.message);
      retry();
      return;
    }
    navigate('/', { replace: true });
    signedIn(me);
  });
  return (
    <AuthFrame
      title={`Welcome to ${APP_NAME}`}
      intro="Create the administrator's account. You can invite everyone else once you are in."
    >
      <form className="stack" onSubmit={form.onSubmit} noValidate>
        <FormFailure failure={form.failure} />
        <TextField
          label="Your name"
          value={name}
          onChange={setName}
          error={form.errors.name}
          autoComplete="name"
          first
          testId="setup-name"
        />
        <TextField
          label="Email"
          type="email"
          value={email}
          onChange={setEmail}
          error={form.errors.email}
          autoComplete="email"
          testId="setup-email"
        />
        <PasswordField
          label="Password"
          value={password}
          onChange={setPassword}
          error={form.errors.password}
          hint={`At least ${MIN_PASSWORD_LENGTH} characters. A few words you will remember work well.`}
          autoComplete="new-password"
          testId="setup-password"
        />
        <BusyButton
          type="submit"
          className="btn primary lg"
          busy={form.busy}
          failed={form.failed}
          data-testid="setup-submit"
        >
          Create account
        </BusyButton>
      </form>
    </AuthFrame>
  );
}
