/**
 * When a session ends mid-work (it timed out, or was ended from another browser), the page stays
 * as it was, unsaved typing included, and this asks the person to sign in again on top of it.
 * Whatever they were doing when it ended did not happen; once signed in they can do it again.
 * The page is kept only for the same person: someone else signing in starts at Home, with nothing
 * the previous person loaded.
 */
import { useState, type ReactElement } from 'react';
import { useLocation, useNavigate } from 'react-router-dom';
import { type Me, SignInBody, signIn } from '../../shared/api/identity';
import { call } from '../api/call';
import { Modal } from '../components/Modal';
import { useToast } from '../toast';
import { FormFailure, PasswordField, TextField } from './fields';
import { useCheckedForm } from './form';
import { useIdentity } from './IdentityProvider';
import { keptAcrossReload, keptAnything } from '../kept';
import { signInFor } from './next';
import { BusyButton } from '../components/BusyButton';

export function SessionEndedDialog({ me }: { me: Me }): ReactElement {
  const { signedIn, signOut } = useIdentity();
  const navigate = useNavigate();
  const { pathname, search } = useLocation();
  const toast = useToast();
  const [email, setEmail] = useState(me.email ?? '');
  const [password, setPassword] = useState('');
  const form = useCheckedForm(SignInBody, { email, password }, async (body) => {
    const again = await call(signIn, { body });
    signedIn(again);
    if (again.id === me.id) {
      toast('ok', 'Signed in again. Repeat your last step if it did not go through.');
    } else {
      navigate('/');
    }
  });
  // leaving goes to the sign-in page, which brings the person back here afterwards
  const leave = (): void => {
    void signOut({ ended: true }).then(() => navigate(signInFor(pathname + search, me.id)));
  };
  return (
    <Modal
      title="Your session has ended"
      // Escape, the backdrop or a stray click must not throw away the page underneath: only
      // "Go to sign-in page" leaves
      onClose={leave}
      dismissible={false}
      busy={form.busy}
      onSubmit={form.submit}
      footer={
        <>
          <BusyButton
            type="button"
            className="btn"
            onClick={leave}
            busy={form.busy}
            failed={form.failed}
          >
            Go to sign-in page
          </BusyButton>
          <BusyButton
            type="submit"
            className="btn primary"
            busy={form.busy}
            failed={form.failed}
            data-testid="session-sign-in"
          >
            Sign in
          </BusyButton>
        </>
      }
    >
      <div className="stack" data-testid="session-ended">
        <p className="muted">
          Sign in again to carry on. This page stays as it is, so nothing you typed is lost.
        </p>
        {keptAnything(me.id) && !keptAcrossReload(me.id) ? (
          <p className="banner warn small" data-testid="session-ended-not-kept">
            Going to the sign-in page would lose what you typed: this browser is not keeping it (its
            storage is full or turned off). Sign in here instead to keep it.
          </p>
        ) : null}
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
