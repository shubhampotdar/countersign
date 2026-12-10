/** A workspace: its files, change requests, activity and the rules for merging into Main. */
import { useState, type ReactElement } from 'react';
import { useParams, useSearchParams } from 'react-router-dom';
import { Activity, FileStack, GitPullRequest, Settings, Upload } from 'lucide-react';
import type { WorkspacePageData } from '../../../shared/api/workspaces';
import { T } from '../../../shared/glossary';
import { useApi } from '../../api/hooks';
import { PageState, ReloadFailed } from '../../components/states';
import { EventLine } from '../../components/timeline/Timeline';
import { TabButton, TabList } from '../../components/ui';
import { useCrumbs } from '../../crumbs';
import { AddFileModal } from './AddFileModal';
import { FilesTab } from './FilesTab';
import { RequestsTab } from './RequestsTab';
import { RulesCard } from './RulesCard';

type WorkspaceTab = 'files' | 'requests' | 'activity' | 'settings';

export function WorkspacePage(): ReactElement {
  const { id } = useParams();
  const { data, error, reload } = useApi<WorkspacePageData>(`/workspaces/${id}`);
  // a link to a filtered list of requests (`?status=merged`) opens on the requests
  const [params] = useSearchParams();
  const [tab, setTab] = useState<WorkspaceTab>(params.has('status') ? 'requests' : 'files');
  const [adding, setAdding] = useState(false);
  useCrumbs(data ? [{ label: data.workspace.name }] : null);
  if (!data) return <PageState error={error} onRetry={reload} />;
  const { workspace } = data;
  const openRequests = data.requests.filter((r) => r.status === 'open').length;
  return (
    <div className="page">
      <ReloadFailed error={error} onRetry={reload} />
      <div className="ph">
        <div className="grow">
          <h1>{workspace.name}</h1>
          <div className="sub">{workspace.description}</div>
        </div>
        <div className="actions">
          <button type="button" className="btn" onClick={() => setAdding(true)}>
            <Upload size={15} /> Add a file
          </button>
        </div>
      </div>
      <TabList label="Workspace views">
        <TabButton tab="files" current={tab} onSelect={setTab}>
          <FileStack size={15} /> Files <span className="count">{data.files.length}</span>
        </TabButton>
        <TabButton tab="requests" current={tab} onSelect={setTab} testId="tab-requests">
          <GitPullRequest size={15} /> {T.changeRequests}{' '}
          <span className="count">{openRequests}</span>
        </TabButton>
        <TabButton tab="activity" current={tab} onSelect={setTab}>
          <Activity size={15} /> Activity
        </TabButton>
        <TabButton tab="settings" current={tab} onSelect={setTab}>
          <Settings size={15} /> Rules
        </TabButton>
      </TabList>
      {tab === 'files' ? <FilesTab files={data.files} /> : null}
      {tab === 'requests' ? <RequestsTab requests={data.requests} /> : null}
      {tab === 'activity' ? (
        <div className="card">
          <div className="card-b col" style={{ gap: 2 }}>
            {data.activity.map((event) => (
              <EventLine key={event.id} e={event} showContext />
            ))}
          </div>
        </div>
      ) : null}
      {tab === 'settings' ? <RulesCard workspace={workspace} onSaved={reload} /> : null}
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
  );
}
