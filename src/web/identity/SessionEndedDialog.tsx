/**
 * When a session ends mid-work (it timed out, or was ended from another browser), the page stays
 * as it was, unsaved typing included, and this asks the person to sign in again on top of it.
 * Whatever they were doing when it ended did not happen; once signed in they can do it again.
 */
import { useState, type ReactElement } from 'react';
import { useLocation, useNavigate } from 'react-router-dom';
import { type Me, SignInBody } from '../../shared/api/identity';
import { Modal } from '../components/Modal';
import { useToast } from '../toast';
import { FormFailure, PasswordField, TextField } from './fields';
import { post, useCheckedForm } from './form';
import { useIdentity } from './IdentityProvider';
import { signInFor } from './next';

export function SessionEndedDialog({ me }: { me: Me }): ReactElement {
  const { signedIn, signOut } = useIdentity();
  const navigate = useNavigate();
  const { pathname, search } = useLocation();
  const toast = useToast();
  const [email, setEmail] = useState(me.email ?? '');
  const [password, setPassword] = useState('');
  const form = useCheckedForm(SignInBody, { email, password }, async (body) => {
    const again = await post<Me>('/auth/sign-in', body);
    signedIn(again);
    toast('ok', 'Signed in again. Repeat your last step if it did not go through.');
  });
  // leaving goes to the sign-in page, which brings the person back here afterwards
  const leave = (): void => {
    void signOut().then(() => navigate(signInFor(pathname + search)));
  };
  return (
    <Modal
      title="Your session has ended"
      onClose={leave}
      busy={form.busy}
      onSubmit={form.submit}
      footer={
        <>
          <button type="button" className="btn" onClick={leave} disabled={form.busy}>
            Go to sign-in page
          </button>
          <button
            type="submit"
            className="btn primary"
            disabled={form.busy}
            data-testid="session-sign-in"
          >
            Sign in
          </button>
        </>
      }
    >
      <div className="stack" data-testid="session-ended">
        <p className="muted">
          Sign in again to carry on. This page stays as it is, so nothing you typed is lost.
        </p>
        <FormFailure failure={form.failure} />
        <TextField
          label="Email"
          type="email"
          value={email}
          onChange={setEmail}
          error={form.errors.email}
          autoComplete="username"
        />
        <PasswordField
          label="Password"
          value={password}
          onChange={setPassword}
          error={form.errors.password}
          autoComplete="current-password"
          first
          testId="session-password"
        />
      </div>
    </Modal>
  );
}
