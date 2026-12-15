/** Making an account for someone: their address, name and instance role. */
import { useState, type ReactElement } from 'react';
import type { z } from 'zod';
import { createUser, type AdminUser } from '../../../shared/api/admin';
import type { InstanceRole } from '../../../shared/api/identity';
import { call } from '../../api/call';
import { FormFailure, TextField } from '../../identity/fields';
import { useCheckedForm } from '../../identity/form';
import { BusyButton } from '../../components/BusyButton';

/** The endpoint's own body schema, so the form refuses what the server would. */
const NewAccountBody = createUser.body;

export function NewAccountForm({
  onMade,
}: {
  onMade: (made: { user: AdminUser; link: string }) => void;
}): ReactElement {
  const [name, setName] = useState('');
  const [email, setEmail] = useState('');
  const [role, setRole] = useState<z.infer<typeof InstanceRole>>('member');
  const form = useCheckedForm(NewAccountBody, { name, email, role }, async (body) => {
    onMade(await call(createUser, { body }));
    setName('');
    setEmail('');
  });
  return (
    <form className="card-b col" style={{ gap: 12 }} onSubmit={form.onSubmit} noValidate>
      <div className="row" style={{ alignItems: 'flex-end', flexWrap: 'wrap' }}>
        <div className="grow">
          <TextField
            label="Name"
            value={name}
            onChange={setName}
            error={form.errors.name}
            autoComplete="off"
          />
        </div>
        <div className="grow">
          <TextField
            label="Email"
            type="email"
            value={email}
            onChange={setEmail}
            error={form.errors.email}
            autoComplete="off"
          />
        </div>
        <label className="field">
          Instance role
          <select
            className="select"
            value={role}
            onChange={(e) => setRole(e.target.value === 'admin' ? 'admin' : 'member')}
          >
            <option value="member">Member</option>
            <option value="admin">Administrator</option>
          </select>
        </label>
        <BusyButton type="submit" className="btn primary" busy={form.busy} failed={form.failed}>
          {form.busy ? 'Making…' : 'Make account'}
        </BusyButton>
      </div>
      <FormFailure failure={form.failure} />
    </form>
  );
}
