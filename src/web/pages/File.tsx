/**
 * A file: Main's current version with a preview, its version history,
 * drafts, key outputs and activity, and starting a draft or locking a version.
 */
import { useState, type ReactElement } from 'react';
import { Link, useNavigate, useParams } from 'react-router-dom';
import {
  Activity,
  Download,
  Eye,
  FileInput,
  FileSearch,
  Gauge,
  GitBranch,
  GitCompare,
  GitMerge,
  History,
  Lock,
  Tag,
  Trash2,
} from 'lucide-react';
import type {
  DraftRecord,
  FileDraft,
  FileHistoryVersion,
  FilePageData,
  KeyOutputValue,
  VersionView,
} from '../../shared/api-types';
import { T } from '../../shared/glossary';
import { api, downloadUrl, errorMessage, useApi } from '../api';
import { KindChips } from '../components/Kinds';
import { PlaceCopyModal } from '../components/PlaceCopy';
import { EventLine } from '../components/Timeline';
import {
  ErrorBox,
  FileIcon,
  Loading,
  Modal,
  Person,
  StatusPill,
  TabButton,
  Time,
  useFocusOnMount,
} from '../components/ui';
import { VersionPreview, type NewKeyOutput } from '../components/VersionPreview';
import { useCrumbs } from '../crumbs';
import { plural } from '../format';
import { useToast } from '../toast';

type FileTab = 'preview' | 'history' | 'drafts' | 'activity' | 'outputs';

export function FilePage(): ReactElement {
  const { id } = useParams();
  const { data, error, reload } = useApi<FilePageData>(`/files/${id}`);
  const [tab, setTab] = useState<FileTab>('preview');
  const [starting, setStarting] = useState(false);
  const [tagging, setTagging] = useState<VersionView | null>(null);
  const [placing, setPlacing] = useState(false);
  const toast = useToast();
  useCrumbs(
    data
      ? [{ label: data.workspace.name, to: `/w/${data.workspace.id}` }, { label: data.file.name }]
      : null,
  );
  const makeOutput = async (output: NewKeyOutput): Promise<void> => {
    try {
      await api(`/files/${id}/key-outputs`, { body: output });
      toast('ok', `“${output.label}” is now a key output`);
      reload();
    } catch (e) {
      toast('error', errorMessage(e));
      // the form stays open so the label can be corrected
      throw e;
    }
  };
  const removeOutput = async (outputId: number): Promise<void> => {
    try {
      await api(`/key-outputs/${outputId}`, { method: 'DELETE' });
      reload();
    } catch (e) {
      toast('error', errorMessage(e));
    }
  };
  if (error) {
    return (
      <div className="page">
        <ErrorBox error={error} />
      </div>
    );
  }
  if (!data) {
    return (
      <div className="page">
        <Loading />
      </div>
    );
  }
  const { file, main } = data;
  const activeDrafts = data.drafts.filter((d) => d.status === 'active');
  return (
    <div className="page">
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
              updated <Time iso={main.created_at} /> by{' '}
              <Person id={main.author_id} withAvatar={false} />
            </span>
          </div>
        </div>
        <div className="actions">
          <a className="btn" href={downloadUrl(main.id)}>
            <Download size={15} /> Download
          </a>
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
        </div>
      </div>
      <div className="banner info small mb">
        <GitBranch size={16} />
        <div>
          {T.main} is the agreed version and is protected. To change it, start a draft, make your
          edits, and ask for review. Approved changes are merged into {T.main}.
        </div>
      </div>
      <LockedVersions data={data} />
      <div className="tabs">
        <TabButton tab="preview" current={tab} onSelect={setTab}>
          <FileSearch size={15} /> {T.main}
        </TabButton>
        <TabButton tab="history" current={tab} onSelect={setTab} testId="tab-history">
          <History size={15} /> Version history{' '}
          <span className="count">{data.versions.length}</span>
        </TabButton>
        <TabButton tab="drafts" current={tab} onSelect={setTab}>
          <GitBranch size={15} /> {T.drafts} <span className="count">{activeDrafts.length}</span>
        </TabButton>
        {file.kind === 'xlsx' ? (
          <TabButton tab="outputs" current={tab} onSelect={setTab} testId="tab-outputs">
            <Gauge size={15} /> Key outputs <span className="count">{data.keyOutputs.length}</span>
          </TabButton>
        ) : null}
        <TabButton tab="activity" current={tab} onSelect={setTab}>
          <Activity size={15} /> Activity
        </TabButton>
      </div>
      {tab === 'preview' ? (
        <VersionPreview
          versionId={main.id}
          fileId={file.id}
          blame
          onMakeOutput={file.kind === 'xlsx' ? makeOutput : undefined}
          outputs={data.keyOutputs}
        />
      ) : null}
      {tab === 'outputs' ? (
        <OutputsTab mainNumber={main.number} outputs={data.keyOutputs} onRemove={removeOutput} />
      ) : null}
      {tab === 'history' ? <HistoryTab data={data} onLock={setTagging} /> : null}
      {tab === 'drafts' ? <DraftsTab drafts={data.drafts} /> : null}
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
        <PlaceCopyModal fileId={file.id} kind={file.kind} onClose={() => setPlacing(false)} />
      ) : null}
      {tagging ? (
        <TagModal
          version={tagging}
          onClose={() => setTagging(null)}
          onDone={() => {
            setTagging(null);
            reload();
          }}
        />
      ) : null}
    </div>
  );
}

/** A version's name: a padlock when it is locked, a tag otherwise; nothing when unnamed. */
function VersionTag({ version }: { version: VersionView }): ReactElement | null {
  if (!version.tag) return null;
  if (version.locked) {
    return (
      <span className="lock-tag">
        <Lock size={10} /> {version.tag}
      </span>
    );
  }
  return (
    <span className="tag release">
      <Tag size={10} /> {version.tag}
    </span>
  );
}

/** Locked versions other than the current one, each a click away from "what changed since". */
function LockedVersions({ data }: { data: FilePageData }): ReactElement | null {
  const locked = data.versions.filter((v) => v.locked && v.id !== data.main.id);
  if (locked.length === 0) return null;
  return (
    <div className="card mb" data-testid="locked-versions">
      <div className="list">
        {locked.map((v) => (
          <div key={v.id} className="list-item">
            <span className="lock-tag">
              <Lock size={11} /> {v.tag}
            </span>
            <span className="small muted grow">
              {T.main} version {v.number} · locked {v.locked_at ? <Time iso={v.locked_at} /> : null}{' '}
              by {v.locked_by ? <Person id={v.locked_by} withAvatar={false} /> : null}
            </span>
            <Link
              className="btn sm primary"
              to={`/f/${data.file.id}/since/${v.id}`}
              data-testid={`since-${v.id}`}
            >
              <GitCompare size={13} /> What changed since {v.tag}
            </Link>
          </div>
        ))}
      </div>
    </div>
  );
}

function OutputsTab({
  mainNumber,
  outputs,
  onRemove,
}: {
  mainNumber: number;
  outputs: KeyOutputValue[];
  onRemove: (outputId: number) => Promise<void>;
}): ReactElement {
  return (
    <div className="card" data-testid="outputs-card">
      <div className="card-h">
        <Gauge size={16} />
        <h3 className="grow">Key outputs</h3>
        <span className="small muted">
          Values on {T.main} version {mainNumber}
        </span>
      </div>
      <div className="card-b small muted" style={{ paddingBottom: 0 }}>
        The numbers reviewers care about. Every draft and change request shows how they move, and
        the workspace’s sign-off rule watches them. To add one, select a cell on the {T.main} tab
        and choose <b>Make this a key output</b>. They follow their cell when rows are inserted or
        deleted.
      </div>
      <table className="impact-table" style={{ marginTop: 12 }}>
        <thead>
          <tr>
            <th>Label</th>
            <th>Cell</th>
            <th className="num">Value now</th>
            <th aria-hidden />
          </tr>
        </thead>
        <tbody>
          {outputs.length === 0 ? (
            <tr>
              <td colSpan={4} className="muted">
                No key outputs yet.
              </td>
            </tr>
          ) : null}
          {outputs.map((output) => (
            <tr key={output.id} data-testid="output-row">
              <td className="bold">{output.label}</td>
              <td className="mono">
                {output.reading ? (
                  `${output.reading.sheet}!${output.reading.addr}`
                ) : (
                  <span className="warn-text">cell no longer found</span>
                )}
              </td>
              <td className="num bold">{output.reading?.text ?? '—'}</td>
              <td className="num">
                <button
                  type="button"
                  className="btn sm ghost"
                  title="Remove"
                  aria-label={`Remove ${output.label}`}
                  onClick={() => void onRemove(output.id)}
                >
                  <Trash2 size={13} />
                </button>
              </td>
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

function HistoryTab({
  data,
  onLock,
}: {
  data: FilePageData;
  onLock: (version: VersionView) => void;
}): ReactElement {
  return (
    <div className="card">
      <div className="list">
        {data.versions.map((version, index) => (
          <HistoryRow
            key={version.id}
            data={data}
            version={version}
            // versions are newest first, so the one before this is next in the list
            previous={data.versions[index + 1]}
            isCurrent={index === 0}
            onLock={onLock}
          />
        ))}
      </div>
    </div>
  );
}

function HistoryRow({
  data,
  version,
  previous,
  isCurrent,
  onLock,
}: {
  data: FilePageData;
  version: FileHistoryVersion;
  previous: FileHistoryVersion | undefined;
  isCurrent: boolean;
  onLock: (version: VersionView) => void;
}): ReactElement {
  const merged = version.source === 'merge';
  const counts = version.changes?.counts;
  return (
    <div className="list-item" data-testid="version-row">
      <span className={`tl-icon ${merged ? 'merged' : 'brand'}`} style={{ border: 0 }}>
        {merged ? <GitMerge size={15} /> : <History size={15} />}
      </span>
      <div className="grow" style={{ minWidth: 0 }}>
        <div className="row" style={{ gap: 8 }}>
          <b>Version {version.number}</b>
          {isCurrent ? <span className="tag main">current</span> : null}
          <VersionTag version={version} />
        </div>
        <div className="small mt-sm">
          {version.cr ? (
            <>
              From{' '}
              <Link to={`/cr/${version.cr.id}`}>
                #{version.cr.number} {version.cr.title}
              </Link>{' '}
              (by <Person id={version.cr.author_id} withAvatar={false} />)
            </>
          ) : (
            version.message
          )}
        </div>
        <div className="small muted mt-sm">
          {merged ? 'Merged' : 'Added'} by <Person id={version.author_id} withAvatar={false} /> ·{' '}
          <Time iso={version.created_at} />
        </div>
        {counts ? (
          <div className="mt-sm">
            <KindChips kind={data.file.kind} counts={counts} compact testId="version-kinds" />
          </div>
        ) : null}
      </div>
      <div className="row" style={{ gap: 6 }}>
        {previous ? (
          <Link className="btn sm" to={`/v/${version.id}?compare=${previous.id}`}>
            <GitCompare size={13} /> What changed
          </Link>
        ) : null}
        <Link className="btn sm" to={`/v/${version.id}`}>
          <Eye size={13} /> View
        </Link>
        <a className="btn sm" href={downloadUrl(version.id)} aria-label="Download">
          <Download size={13} />
        </a>
        <LockAction fileId={data.file.id} version={version} isCurrent={isCurrent} onLock={onLock} />
      </div>
    </div>
  );
}

/** A locked version links to "since then" (except the current one, where nothing has changed since); others can be locked. */
function LockAction({
  fileId,
  version,
  isCurrent,
  onLock,
}: {
  fileId: number;
  version: VersionView;
  isCurrent: boolean;
  onLock: (version: VersionView) => void;
}): ReactElement | null {
  if (!version.locked) {
    return (
      <button
        type="button"
        className="btn sm ghost"
        onClick={() => onLock(version)}
        title="Name and lock this version"
        data-testid={`lock-${version.number}`}
      >
        <Lock size={13} />
      </button>
    );
  }
  if (isCurrent) return null;
  return (
    <Link className="btn sm" to={`/f/${fileId}/since/${version.id}`}>
      Since then
    </Link>
  );
}

function draftState(draft: DraftRecord): string {
  return draft.status === 'active' ? 'not in review yet' : draft.status;
}

function DraftsTab({ drafts }: { drafts: FileDraft[] }): ReactElement {
  return (
    <div className="card">
      <div className="list">
        {drafts.length === 0 ? <div className="empty">No drafts yet.</div> : null}
        {drafts.map((draft) => (
          <div key={draft.id} className="list-item">
            <GitBranch size={18} color="var(--muted)" />
            <div className="grow">
              <Link to={`/d/${draft.id}`} className="bold">
                {draft.name}
              </Link>
              <div className="small muted mt-sm">
                started by <Person id={draft.created_by} withAvatar={false} />{' '}
                <Time iso={draft.created_at} /> from {T.main} version {draft.base.number} ·{' '}
                {plural(draft.versions, 'draft version')}
              </div>
            </div>
            {draft.cr ? (
              <Link to={`/cr/${draft.cr.id}`} className="row small" style={{ gap: 6 }}>
                <StatusPill status={draft.cr.status} /> #{draft.cr.number}
              </Link>
            ) : (
              <span className="tag">{draftState(draft)}</span>
            )}
          </div>
        ))}
      </div>
    </div>
  );
}

function StartDraftModal({
  fileId,
  mainNumber,
  onClose,
}: {
  fileId: number;
  mainNumber: number;
  onClose: () => void;
}): ReactElement {
  const navigate = useNavigate();
  const toast = useToast();
  const [name, setName] = useState('');
  const nameInput = useFocusOnMount<HTMLInputElement>();
  const start = async (): Promise<void> => {
    try {
      const draft = await api<DraftRecord>(`/files/${fileId}/drafts`, { body: { name } });
      navigate(`/d/${draft.id}`);
    } catch (e) {
      toast('error', errorMessage(e));
    }
  };
  return (
    <Modal
      title={T.startDraft}
      onClose={onClose}
      footer={
        <>
          <button type="button" className="btn" onClick={onClose}>
            Cancel
          </button>
          <button
            type="button"
            className="btn primary"
            disabled={!name.trim()}
            onClick={start}
            data-testid="create-draft"
          >
            Start draft
          </button>
        </>
      }
    >
      <label className="field">
        What are you working on?
        <input
          ref={nameInput}
          className="input"
          value={name}
          onChange={(e) => setName(e.target.value)}
          onKeyDown={(e) => {
            if (e.key === 'Enter' && name.trim()) void start();
          }}
          placeholder="e.g. 2027 opex budget"
          data-testid="draft-name"
        />
        <span className="hint">
          Your draft starts as a copy of {T.main} version {mainNumber}. {T.main} is not affected
          until your changes are approved and merged.
        </span>
      </label>
    </Modal>
  );
}

function TagModal({
  version,
  onClose,
  onDone,
}: {
  version: VersionView;
  onClose: () => void;
  onDone: () => void;
}): ReactElement {
  const toast = useToast();
  const [name, setName] = useState('');
  const nameInput = useFocusOnMount<HTMLInputElement>();
  const save = async (): Promise<void> => {
    try {
      await api(`/versions/${version.id}/lock`, { body: { name } });
      onDone();
      toast('ok', `Version ${version.number} locked as “${name}”`);
    } catch (e) {
      toast('error', errorMessage(e));
    }
  };
  return (
    <Modal
      title={`Name and lock version ${version.number}`}
      onClose={onClose}
      footer={
        <>
          <button type="button" className="btn" onClick={onClose}>
            Cancel
          </button>
          <button
            type="button"
            className="btn primary"
            disabled={!name.trim()}
            onClick={save}
            data-testid="lock-save"
          >
            <Lock size={14} /> Lock
          </button>
        </>
      }
    >
      <label className="field">
        Name
        <input
          ref={nameInput}
          className="input"
          value={name}
          onChange={(e) => setName(e.target.value)}
          placeholder="e.g. IC version, Sent to lender 12 Nov, Execution version"
          data-testid="lock-name"
        />
        <span className="hint">
          A locked version keeps this name for good and appears at the top of the file page, one
          click away from “what changed since”.
        </span>
      </label>
    </Modal>
  );
}
