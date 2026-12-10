// @vitest-environment jsdom
/** Forms checked with the contract's schemas: what the server refuses lands where it can be seen. */
import { fireEvent, render, screen, waitFor } from '@testing-library/react';
import { useState, type ReactElement } from 'react';
import { describe, expect, it } from 'vitest';
import { z } from 'zod';
import { FormFailure, TextField } from '../../src/web/identity/fields';
import { acceptInvitation } from '../../src/shared/api/invitations';
import { call } from '../../src/web/api/call';
import { useCheckedForm } from '../../src/web/identity/form';
import { failing, fakeApi } from './fake-api';

const Body = z.strictObject({ name: z.string().min(1), token: z.string() });

/** A form with one visible field, `name`; the token it sends has no field. */
function NameForm({ label }: { label: string }): ReactElement {
  const [name, setName] = useState('');
  const form = useCheckedForm(Body, { name, token: 'tok' }, async (body) => {
    await call(acceptInvitation, { body });
  });
  return (
    <form onSubmit={form.onSubmit} noValidate aria-label={label}>
      <FormFailure failure={form.failure} />
      <TextField
        label={`${label} name`}
        value={name}
        onChange={setName}
        error={form.errors.name}
        autoComplete="off"
      />
      <button type="submit">Send {label}</button>
    </form>
  );
}

const refusedToken = failing(400, 'This invitation link does not work.', {
  fields: [{ path: 'token', message: 'unknown token' }],
});

describe('a checked form', () => {
  it('shows a server complaint about a field it has no box for as the form’s own failure', async () => {
    fakeApi({ '/invitations/accept': refusedToken });
    render(<NameForm label="Invite" />);
    fireEvent.change(screen.getByLabelText('Invite name'), { target: { value: 'Ada' } });
    fireEvent.click(screen.getByRole('button', { name: 'Send Invite' }));
    expect((await screen.findByRole('alert')).textContent).toContain(
      'This invitation link does not work.',
    );
  });

  it('moves focus to its own first field to fix, not another form’s', async () => {
    fakeApi({ '/invitations/accept': refusedToken });
    render(
      <>
        <NameForm label="Other" />
        <NameForm label="This" />
      </>,
    );
    // the other form is left with a field marked wrong
    fireEvent.click(screen.getByRole('button', { name: 'Send Other' }));
    await waitFor(() =>
      expect(screen.getByLabelText('Other name').getAttribute('aria-invalid')).toBe('true'),
    );
    fireEvent.click(screen.getByRole('button', { name: 'Send This' }));
    await waitFor(() => expect(document.activeElement).toBe(screen.getByLabelText('This name')));
  });
});

describe('a field', () => {
  it('is announced as required, unless it is marked optional, which its label says', () => {
    render(
      <>
        <TextField label="Name" value="" onChange={() => undefined} autoComplete="name" />
        <TextField label="Team" value="" onChange={() => undefined} autoComplete="off" optional />
      </>,
    );
    const name = screen.getByLabelText('Name') as HTMLInputElement;
    const team = screen.getByLabelText('Team (optional)') as HTMLInputElement;
    expect({ name: name.required, team: team.required }).toEqual({ name: true, team: false });
  });
});
