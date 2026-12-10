/**
 * The home page when there is no workspace to show: a fresh install, or someone in none yet. It
 * says what comes first, and offers it, where the person may create a workspace; otherwise it says
 * whom to ask.
 */
import { useState, type ReactElement } from 'react';
import { FilePlus2, Plus, UserPlus } from 'lucide-react';
import { T } from '../../shared/glossary';
import { useIdentity } from '../identity/IdentityProvider';
import { NewWorkspaceModal, creationRefusal } from './NewWorkspace';

export function FirstRun(): ReactElement {
  const { state } = useIdentity();
  const [creating, setCreating] = useState(false);
  if (creationRefusal(state) !== null) {
    return (
      <div className="card card-b" data-testid="first-run">
        <h2>You are not in any workspace yet</h2>
        <p className="muted mt-sm">
          Workspaces on this server are created by its administrators. Ask one of them, or the owner
          of a workspace you work in, to invite you: the invitation link brings you straight in.
        </p>
      </div>
    );
  }
  return (
    <div className="card card-b first-run" data-testid="first-run">
      <h2>Start with a workspace</h2>
      <p className="muted mt-sm">
        A workspace holds the files a team agrees on, and the rules for changing them.
      </p>
      <ol className="first-run-steps">
        <li>
          <Plus size={16} aria-hidden /> <b>Create a workspace</b> for a deal, a fund or a model.
        </li>
        <li>
          <FilePlus2 size={16} aria-hidden /> <b>Add a file</b>, a workbook or a document: it
          becomes {T.main}, the copy everyone agrees on.
        </li>
        <li>
          <UserPlus size={16} aria-hidden /> <b>Invite</b> the people who review and change it, from
          the workspace’s Settings tab.
        </li>
      </ol>
      <button type="button" className="btn primary" onClick={() => setCreating(true)}>
        <Plus size={15} /> Create a workspace
      </button>
      {creating ? <NewWorkspaceModal onClose={() => setCreating(false)} /> : null}
    </div>
  );
}
