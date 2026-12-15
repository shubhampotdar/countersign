/**
 * Changing your password. The server checks the current one (a wrong one comes back as a problem
 * with that field) and signs out every other browser where you are signed in.
 */
import { useState, type ReactElement } from 'react';
import { MIN_PASSWORD_LENGTH } from '../../../shared/api/common';
import { ChangePasswordBody, changePassword } from '../../../shared/api/identity';
import { call } from '../../api/call';
import { FormFailure, PasswordField } from '../../identity/fields';
import { useCheckedForm } from '../../identity/form';
import { useToast } from '../../toast';
import { BusyButton } from '../../components/BusyButton';

export function PasswordSection(): ReactElement {
  const toast = useToast();
  const [currentPassword, setCurrent] = useState('');
  const [newPassword, setNew] = useState('');
  const form = useCheckedForm(
    ChangePasswordBody,
    { currentPassword, newPassword },
    async (body) => {
      await call(changePassword, { body });
      setCurrent('');
      setNew('');
      toast('ok', 'Password changed. Every other browser where you were signed in is signed out.');
    },
  );
  return (
    <form
      className="card-b col"
      style={{ gap: 12, maxWidth: 480 }}
      onSubmit={form.onSubmit}
      noValidate
    >
      <PasswordField
        label="Current password"
        testId="change-current-password"
        value={currentPassword}
        onChange={setCurrent}
        error={form.errors.currentPassword}
        autoComplete="current-password"
      />
      <PasswordField
        label="New password"
        testId="change-new-password"
        value={newPassword}
        onChange={setNew}
        error={form.errors.newPassword}
        autoComplete="new-password"
        hint={`At least ${MIN_PASSWORD_LENGTH} characters. A few unrelated words make a good one.`}
      />
      <FormFailure failure={form.failure} />
      <div>
        <BusyButton type="submit" className="btn primary" busy={form.busy} failed={form.failed}>
          {form.busy ? 'Changing…' : 'Change password'}
        </BusyButton>
      </div>
    </form>
  );
}
