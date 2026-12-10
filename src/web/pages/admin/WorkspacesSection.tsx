/**
 * Every workspace on the instance and who owns it. An administrator who is not an owner can make
 * themself one (for a workspace whose owners have left); that is recorded in the audit log,
 * and the dialog says so first.
 */
import { useState, type ReactElement } from 'react';
import { Link } from 'react-router-dom';
import { claimWorkspace, listAllWorkspaces, type AdminWorkspace } from '../../../shared/api/admin';
import { call } from '../../api/call';
import { useAction } from '../../api/hooks';
import { usePages } from '../../api/usePages';
import { ConfirmDialog } from '../../components/ConfirmDialog';
import { ErrorState } from '../../components/states';
import { plural } from '../../format';
import { useSession } from '../../session';
import { useToast } from '../../toast';
import { MoreButton } from '../../components/MoreButton';
import { useFocusAfterRemoval } from '../../components/useFocusAfterRemoval';
import { ROLE_WORDS } from '../workspace/settings/roles';

export function WorkspacesSection(): ReactElement {
  const toast = useToast();
  const { refreshBoot } = useSession();
  const workspaces = usePages(listAllWorkspaces, {});
  const claiming = useAction({ inDialog: true });
  const [chosen, setChosen] = useState<AdminWorkspace | null>(null);
  const { headingRef, removed } = useFocusAfterRemoval<HTMLHeadingElement>();
  const claim = (workspace: AdminWorkspace): Promise<boolean> =>
    claiming.run(async () => {
      await call(claimWorkspace, { params: { id: workspace.id } });
      setChosen(null);
      toast('ok', `You are now an owner of ${workspace.name}`);
      refreshBoot();
      removed();
      workspaces.reload();
    });
  return (
    <div>
      <div className="card-h">
        <h3 className="grow" ref={headingRef} tabIndex={-1}>
          Every workspace
        </h3>
      </div>
      {workspaces.error && !workspaces.items ? (
        <div className="card-b">
          <ErrorState error={workspaces.error} onRetry={workspaces.reload} />
        </div>
      ) : null}
      <div className="list" data-testid="all-workspaces">
        {workspaces.items?.map((workspace) => (
          <div className="list-item" key={workspace.id}>
            <div className="grow" style={{ minWidth: 0 }}>
              <div className="bold">
                {workspace.yourRole ? (
                  <Link to={`/w/${workspace.id}`}>{workspace.name}</Link>
                ) : (
                  workspace.name
                )}
              </div>
              <div className="small muted">
                {workspace.owners.length
                  ? `Owned by ${workspace.owners.map((o) => o.name).join(', ')}`
                  : 'No owner'}{' '}
                · {plural(workspace.members, 'member')}
              </div>
            </div>
            {workspace.yourRole ? (
              <span className="tag">You: {ROLE_WORDS[workspace.yourRole]}</span>
            ) : null}
            {workspace.yourRole === 'owner' ? null : (
              <button
                type="button"
                className="btn sm"
                aria-label={`Become an owner of ${workspace.name}`}
                onClick={() => setChosen(workspace)}
              >
                Become an owner
              </button>
            )}
          </div>
        ))}
        <MoreButton more={workspaces.more} busy={workspaces.loadingMore} />
      </div>
      {chosen ? (
        <ConfirmDialog
          title={`Become an owner of ${chosen.name}?`}
          confirmLabel="Become an owner"
          busy={claiming.busy}
          failure={claiming.failure}
          onConfirm={() => void claim(chosen)}
          onCancel={() => setChosen(null)}
        >
          You will see and run everything in it, as its owners do. This is recorded in the audit
          log, so the workspace’s people can be told why.
        </ConfirmDialog>
      ) : null}
    </div>
  );
}
