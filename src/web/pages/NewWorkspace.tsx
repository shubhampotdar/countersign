/**
 * Creating a workspace, from the home page. The instance says who may (`workspaceCreation`):
 * anyone signed in, or administrators only; to anyone else the button is disabled with the
 * reason. The person who creates it becomes its owner.
 */
import { useId, useState, type ReactElement } from 'react';
import { useNavigate } from 'react-router-dom';
import { Plus } from 'lucide-react';
import { CreateWorkspaceBody, createWorkspace } from '../../shared/api/workspaces';
import { call } from '../api/call';
import { Modal } from '../components/Modal';
import { useIdentity, type IdentityState } from '../identity/IdentityProvider';
import { TextField } from '../identity/fields';
import { useCheckedForm } from '../identity/form';
import { useSession } from '../session';
import { useToast } from '../toast';
import { BusyButton } from '../components/BusyButton';

/** Why this person may not create a workspace, or null when they may. */
export function creationRefusal(state: IdentityState): string | null {
  if (state.status !== 'signed-in' && state.status !== 'demo') return null;
  if (state.instance.workspaceCreation === 'anyone') return null;
  if (state.status === 'signed-in' && state.me.role === 'admin') return null;
  return 'Only administrators can create workspaces here.';
}

export function NewWorkspaceModal({ onClose }: { onClose: () => void }): ReactElement {
  const navigate = useNavigate();
  const toast = useToast();
  const { refreshBoot } = useSession();
  const [name, setName] = useState('');
  const [description, setDescription] = useState('');
  const form = useCheckedForm(CreateWorkspaceBody, { name, description }, async (body) => {
    const made = await call(createWorkspace, { body });
    toast('ok', `${made.name} created. You are its owner.`);
    refreshBoot();
    navigate(`/w/${made.id}`);
  });
  return (
    <Modal
      title="New workspace"
      onClose={onClose}
      onSubmit={form.submit}
      busy={form.busy}
      failure={form.failure}
      footer={
        <>
          <BusyButton
            type="button"
            className="btn"
            onClick={onClose}
            busy={form.busy}
            failed={form.failed}
          >
            Cancel
          </BusyButton>
          <BusyButton type="submit" className="btn primary" busy={form.busy} failed={form.failed}>
            {form.busy ? 'Creating…' : 'Create workspace'}
          </BusyButton>
        </>
      }
    >
      <TextField
        label="Name"
        testId="new-workspace-name"
        value={name}
        onChange={setName}
        error={form.errors.name}
        autoComplete="off"
        first
      />
      <TextField
        label="Description"
        value={description}
        onChange={setDescription}
        error={form.errors.description}
        autoComplete="off"
        optional
      />
      <div className="small muted">
        You become its owner, and it starts with the usual rules for merging: one approval, checks
        must pass, and approvals are dismissed when a draft changes. Invite people from its Settings
        tab.
      </div>
    </Modal>
  );
}

export function NewWorkspaceButton(): ReactElement {
  const { state } = useIdentity();
  const [open, setOpen] = useState(false);
  const reasonId = useId();
  const refused = creationRefusal(state);
  return (
    <div className="col" style={{ alignItems: 'flex-end', gap: 4 }}>
      <button
        type="button"
        className="btn primary"
        disabled={refused !== null}
        aria-describedby={refused ? reasonId : undefined}
        onClick={() => setOpen(true)}
        data-testid="new-workspace"
      >
        <Plus size={15} /> New workspace
      </button>
      {refused ? (
        <span id={reasonId} className="small muted">
          {refused}
        </span>
      ) : null}
      {open ? <NewWorkspaceModal onClose={() => setOpen(false)} /> : null}
    </div>
  );
}
