/**
 * A file: Main's current version with a preview, its version history, drafts, key outputs and
 * activity, and the ways to change it: start a draft, place a returned copy, lock a version.
 */
import { useState, type ReactElement } from 'react';
import { useParams } from 'react-router-dom';
import { Activity, Download, FileInput, FileSearch, Gauge, GitBranch, History } from 'lucide-react';
import {
  addKeyOutput,
  getFile,
  listFileDrafts,
  listFileVersions,
  removeKeyOutput,
} from '../../../shared/api/files';
import type { VersionView } from '../../../shared/api/records';
import { T } from '../../../shared/glossary';
import { can } from '../../access';
import { useSession } from '../../session';
import { call } from '../../api/call';
import { RoleNote } from '../../components/RoleNote';
import { useAction, useApi } from '../../api/hooks';
import { useRest } from '../../api/useRest';
import { MoreButton } from '../../components/MoreButton';
import { PlaceCopyModal } from '../../components/PlaceCopy';
import { readHeld } from '../../components/held-copy';
import { PageState, ReloadFailed } from '../../components/states';
import { EventLine } from '../../components/timeline/Timeline';
import { FileIcon, Person, TabButton, TabList, Time } from '../../components/ui';
import type { NewKeyOutput } from '../../components/version-preview/preview';
import { VersionPreview } from '../../components/version-preview/VersionPreview';
import { useCrumbs } from '../../crumbs';
import { useToast } from '../../toast';
import { DefaultReviewers } from './DefaultReviewers';
import { DraftsTab } from './DraftsTab';
import { HistoryTab } from './HistoryTab';
import { LockedVersions } from './LockedVersions';
import { LockVersionModal } from './LockVersionModal';
import { OutputsTab } from './OutputsTab';
import { StartDraftModal } from './StartDraftModal';
import { VersionTag } from './VersionTag';
import { VersionDownload } from '../../components/DownloadButton';
import { KnownPeople } from '../../people';

type FileTab = 'preview' | 'history' | 'drafts' | 'activity' | 'outputs';

export function FilePage(): ReactElement {
  const { id } = useParams();
  const { data, error, reload } = useApi(getFile, id ? { params: { id } } : null);
  const { userId } = useSession();
  const [tab, setTab] = useState<FileTab>('preview');
  const [starting, setStarting] = useState(false);
  const [locking, setLocking] = useState<VersionView | null>(null);
  // a returned copy read before the page loaded again is taken up where it was
  const [placing, setPlacing] = useState(() => id !== undefined && readHeld(Number(id)) !== null);
  const toast = useToast();
  const { run } = useAction();
  const listInput = id ? { params: { id } } : null;
  const versions = useRest(
    listFileVersions,
    listInput,
    data ? { items: data.versions, nextCursor: data.versionsNextCursor } : null,
  );
  const drafts = useRest(
    listFileDrafts,
    listInput,
    data ? { items: data.drafts, nextCursor: data.draftsNextCursor } : null,
  );
  useCrumbs(
    data
      ? [{ label: data.workspace.name, to: `/w/${data.workspace.id}` }, { label: data.file.name }]
      : null,
  );
  if (!data) return <PageState error={error} onRetry={reload} />;
  const { file, main } = data;
  const contributes = can(data.access, 'contribute');
  const manages = can(data.access, 'manage');
  const makeOutput = (output: NewKeyOutput): Promise<boolean> =>
    run(async () => {
      await call(addKeyOutput, { params: { id: file.id }, body: output });
      toast('ok', `“${output.label}” is now a key output`);
      reload();
    });
  const removeOutput = (outputId: number): Promise<boolean> =>
    run(async () => {
      await call(removeKeyOutput, { params: { id: outputId } });
      reload();
    });
  const versionItems = versions.items ?? data.versions;
  const draftItems = drafts.items ?? data.drafts;
  return (
    // the people this page's data names, for every name shown on it
    <KnownPeople users={{ ...data.users, ...versions.users, ...drafts.users }}>
      <div className="page">
        <ReloadFailed error={error} onRetry={reload} />
        <div className="ph">
          <FileIcon kind={file.kind} />
          <div className="grow">
            <h1>{file.name}</h1>
            <div className="sub">
              <span className="tag main">
                {T.main} · version {main.number}
              </span>
              <VersionTag version={main} />
              <span>
                updated <Time iso={main.createdAt} /> by{' '}
                <Person id={main.authorId} withAvatar={false} />
              </span>
            </div>
          </div>
          <div className="actions">
            <VersionDownload
              version={main}
              fileName={file.name}
              icon={<Download size={15} />}
              words="Download"
            />
            {contributes ? (
              <>
                <button
                  type="button"
                  className="btn"
                  onClick={() => setPlacing(true)}
                  data-testid="place-copy"
                >
                  <FileInput size={15} /> Upload a returned copy
                </button>
                <button
                  type="button"
                  className="btn primary"
                  onClick={() => setStarting(true)}
                  data-testid="start-draft"
                >
                  <GitBranch size={15} /> {T.startDraft}
                </button>
              </>
            ) : null}
          </div>
        </div>
        <div className="banner info small mb">
          <GitBranch size={16} />
          <div>
            {T.main} is the agreed version and is protected. To change it, start a draft, make your
            edits, and ask for review. Approved changes are merged into {T.main}.
          </div>
        </div>
        <RoleNote access={data.access} relevant={['contribute', 'manage']} />
        <LockedVersions data={data} versions={versionItems} />
        <DefaultReviewers
          fileId={file.id}
          workspaceId={data.workspace.id}
          reviewers={data.defaultReviewers}
          manages={manages}
          onChanged={reload}
        />
        <TabList label="File views">
          <TabButton tab="preview" current={tab} onSelect={setTab}>
            <FileSearch size={15} /> {T.main}
          </TabButton>
          <TabButton tab="history" current={tab} onSelect={setTab} testId="tab-history">
            <History size={15} /> Version history{' '}
            <span className="count">{data.totals.versions}</span>
          </TabButton>
          <TabButton tab="drafts" current={tab} onSelect={setTab}>
            <GitBranch size={15} /> {T.drafts}{' '}
            <span className="count">{data.totals.activeDrafts}</span>
          </TabButton>
          {file.kind === 'xlsx' ? (
            <TabButton tab="outputs" current={tab} onSelect={setTab} testId="tab-outputs">
              <Gauge size={15} /> Key outputs{' '}
              {/* none counted when Main could not be read for them: there may be some */}
              {data.keyOutputsRefusal ? null : (
                <span className="count">{data.keyOutputs.length}</span>
              )}
            </TabButton>
          ) : null}
          <TabButton tab="activity" current={tab} onSelect={setTab}>
            <Activity size={15} /> Activity
          </TabButton>
        </TabList>
        {tab === 'preview' ? (
          <VersionPreview
            versionId={main.id}
            fileId={file.id}
            blame
            onMakeOutput={
              file.kind === 'xlsx' && manages && !data.keyOutputsRefusal ? makeOutput : undefined
            }
            outputs={data.keyOutputs}
          />
        ) : null}
        {tab === 'outputs' ? (
          <OutputsTab
            mainNumber={main.number}
            outputs={data.keyOutputs}
            refusal={data.keyOutputsRefusal}
            onRemove={manages && !data.keyOutputsRefusal ? removeOutput : undefined}
          />
        ) : null}
        {tab === 'history' ? (
          <>
            <HistoryTab
              data={data}
              versions={versionItems}
              onLock={manages ? setLocking : undefined}
            />
            <MoreButton more={versions.more} busy={versions.loadingMore} error={versions.error} />
          </>
        ) : null}
        {tab === 'drafts' ? (
          <>
            <DraftsTab drafts={draftItems} />
            <MoreButton more={drafts.more} busy={drafts.loadingMore} error={drafts.error} />
          </>
        ) : null}
        {tab === 'activity' ? (
          <div className="card">
            <div className="card-b">
              {data.activity.map((event) => (
                <EventLine key={event.id} e={event} showContext />
              ))}
            </div>
          </div>
        ) : null}
        {starting ? (
          <StartDraftModal
            fileId={file.id}
            mainNumber={main.number}
            onClose={() => setStarting(false)}
          />
        ) : null}
        {placing ? (
          <PlaceCopyModal
            fileId={file.id}
            kind={file.kind}
            userId={userId}
            mayChangeOthersDrafts={manages}
            onClose={() => setPlacing(false)}
          />
        ) : null}
        {locking ? (
          <LockVersionModal
            version={locking}
            onClose={() => setLocking(null)}
            onDone={() => {
              setLocking(null);
              reload();
            }}
          />
        ) : null}
      </div>
    </KnownPeople>
  );
}
