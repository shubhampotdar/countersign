/** Your name, title and team, as other people see them beside your work. */
import { useState, type ReactElement } from 'react';
import { type Me, UpdateProfileBody, updateProfile } from '../../../shared/api/identity';
import { call } from '../../api/call';
import { useIdentity } from '../../identity/IdentityProvider';
import { FormFailure, TextField } from '../../identity/fields';
import { useCheckedForm } from '../../identity/form';
import { useSession } from '../../session';
import { useToast } from '../../toast';
import { BusyButton } from '../../components/BusyButton';

export function ProfileSection({ me }: { me: Me }): ReactElement {
  const { signedIn } = useIdentity();
  const { refreshBoot } = useSession();
  const toast = useToast();
  const [name, setName] = useState(me.name);
  const [title, setTitle] = useState(me.title);
  const [team, setTeam] = useState(me.team);
  const form = useCheckedForm(UpdateProfileBody, { name, title, team }, async (body) => {
    const saved = await call(updateProfile, { body });
    // the same person, with the new details everywhere their name is shown
    signedIn(saved);
    refreshBoot();
    toast('ok', 'Profile saved');
  });
  return (
    <form
      className="card-b col"
      style={{ gap: 12, maxWidth: 480 }}
      onSubmit={form.onSubmit}
      noValidate
    >
      <TextField
        label="Name"
        value={name}
        onChange={setName}
        error={form.errors.name}
        autoComplete="name"
      />
      <TextField
        label="Title"
        testId="profile-title"
        value={title}
        onChange={setTitle}
        error={form.errors.title}
        autoComplete="organization-title"
        optional
      />
      <TextField
        label="Team"
        value={team}
        onChange={setTeam}
        error={form.errors.team}
        autoComplete="off"
        optional
      />
      <TextField
        label="Email"
        value={me.email ?? ''}
        onChange={() => undefined}
        autoComplete="email"
        readOnly
        hint="Ask an administrator to change the address you sign in with."
      />
      <FormFailure failure={form.failure} />
      <div>
        <BusyButton type="submit" className="btn primary" busy={form.busy} failed={form.failed}>
          {form.busy ? 'Saving…' : 'Save profile'}
        </BusyButton>
      </div>
    </form>
  );
}
