/** A workspace: its files, change requests, activity, and its settings (merge rules and members). */
import { useState, type ReactElement } from 'react';
import { useParams, useSearchParams } from 'react-router-dom';
import { Activity, FileStack, GitPullRequest, Settings, Upload } from 'lucide-react';
import {
  getWorkspace,
  listWorkspaceChangeRequests,
  listWorkspaceFiles,
} from '../../../shared/api/workspaces';
import { T } from '../../../shared/glossary';
import { can } from '../../access';
import { useApi } from '../../api/hooks';
import { useRest } from '../../api/useRest';
import { MoreButton } from '../../components/MoreButton';
import { RoleNote } from '../../components/RoleNote';
import { PageState, ReloadFailed } from '../../components/states';
import { EventLine } from '../../components/timeline/Timeline';
import { TabButton, TabList } from '../../components/ui';
import { useCrumbs } from '../../crumbs';
import { AddFileModal } from './AddFileModal';
import { FilesTab } from './FilesTab';
import { RequestsTab } from './RequestsTab';
import { SettingsTab } from './settings/SettingsTab';
import { KnownPeople } from '../../people';

type WorkspaceTab = 'files' | 'requests' | 'activity' | 'settings';

export function WorkspacePage(): ReactElement {
  const { id } = useParams();
  const { data, error, reload } = useApi(getWorkspace, id ? { params: { id } } : null);
  // a link to a filtered list of requests (`?status=merged`) opens on the requests
  const [params] = useSearchParams();
  const [tab, setTab] = useState<WorkspaceTab>(params.has('status') ? 'requests' : 'files');
  const [adding, setAdding] = useState(false);
  const listInput = id ? { params: { id } } : null;
  const files = useRest(
    listWorkspaceFiles,
    listInput,
    data ? { items: data.files, nextCursor: data.filesNextCursor } : null,
  );
  const requests = useRest(
    listWorkspaceChangeRequests,
    listInput,
    data ? { items: data.requests, nextCursor: data.requestsNextCursor } : null,
  );
  useCrumbs(data ? [{ label: data.workspace.name }] : null);
  if (!data) return <PageState error={error} onRetry={reload} />;
  const { workspace } = data;
  const fileItems = files.items ?? data.files;
  const requestItems = requests.items ?? data.requests;
  return (
    // the people this page's data names, for every name shown on it
    <KnownPeople users={{ ...data.users, ...files.users, ...requests.users }}>
      <div className="page">
        <ReloadFailed error={error} onRetry={reload} />
        <div className="ph">
          <div className="grow">
            <h1>{workspace.name}</h1>
            <div className="sub">{workspace.description}</div>
          </div>
          {can(data.access, 'contribute') ? (
            <div className="actions">
              <button
                type="button"
                className="btn"
                onClick={() => setAdding(true)}
                data-testid="add-file"
              >
                <Upload size={15} /> Add a file
              </button>
            </div>
          ) : null}
        </div>
        {tab === 'settings' ? null : (
          <RoleNote access={data.access} relevant={['comment', 'review', 'contribute']} />
        )}
        <TabList label="Workspace views">
          <TabButton tab="files" current={tab} onSelect={setTab}>
            <FileStack size={15} /> Files <span className="count">{data.totals.files}</span>
          </TabButton>
          <TabButton tab="requests" current={tab} onSelect={setTab} testId="tab-requests">
            <GitPullRequest size={15} /> {T.changeRequests}{' '}
            <span className="count">{data.totals.openRequests}</span>
          </TabButton>
          <TabButton tab="activity" current={tab} onSelect={setTab}>
            <Activity size={15} /> Activity
          </TabButton>
          <TabButton tab="settings" current={tab} onSelect={setTab} testId="tab-settings">
            <Settings size={15} /> Settings
          </TabButton>
        </TabList>
        {tab === 'files' ? (
          <>
            <FilesTab files={fileItems} />
            <MoreButton more={files.more} busy={files.loadingMore} error={files.error} />
          </>
        ) : null}
        {tab === 'requests' ? (
          <>
            <RequestsTab requests={requestItems} totals={data.totals} />
            <MoreButton more={requests.more} busy={requests.loadingMore} error={requests.error} />
          </>
        ) : null}
        {tab === 'activity' ? (
          <div className="card">
            <div className="card-b col" style={{ gap: 2 }}>
              {data.activity.map((event) => (
                <EventLine key={event.id} e={event} showContext />
              ))}
            </div>
          </div>
        ) : null}
        {tab === 'settings' ? (
          <SettingsTab workspace={workspace} access={data.access} onSaved={reload} />
        ) : null}
        {adding ? (
          <AddFileModal
            workspaceId={workspace.id}
            onClose={() => setAdding(false)}
            onDone={() => {
              setAdding(false);
              reload();
            }}
          />
        ) : null}
      </div>
    </KnownPeople>
  );
}
