/**
 * A draft: its changes against the starting point, its versions, uploading a
 * new version, and opening a change request for review.
 */
import { useState, type ReactElement } from 'react';
import { Link, useNavigate, useParams } from 'react-router-dom';
import {
  Download,
  GitBranch,
  GitCompare,
  GitPullRequest,
  Info,
  PencilLine,
  Trash2,
  Upload,
  Wand2,
} from 'lucide-react';
import type { FileKind } from '../../engine/browser';
import type {
  ChangeRequestRecord,
  DraftPageData,
  DraftRecord,
  FileRecord,
  VersionView,
} from '../../shared/api-types';
import { T } from '../../shared/glossary';
import { api, downloadUrl, errorMessage, useApi } from '../api';
import { FileDrop } from '../components/FileDrop';
import { ImpactPanel, changeLink } from '../components/Impact';
import { KindChips } from '../components/Kinds';
import { Avatar, ErrorBox, FileIcon, Loading, Modal, Person, Time } from '../components/ui';
import { useCrumbs } from '../crumbs';
import { fmtBytes } from '../format';
import { useSession } from '../session';
import { useToast } from '../toast';

/** Who the demo suggests as reviewer: General Counsel for documents, the VP for workbooks. */
const SUGGESTED_REVIEWER: Record<FileKind, string> = { docx: 'david', xlsx: 'elena' };

export function DraftPage(): ReactElement {
  const { id } = useParams();
  const { data, error, reload } = useApi<DraftPageData>(`/drafts/${id}`);
  const [asking, setAsking] = useState(false);
  const toast = useToast();
  const navigate = useNavigate();
  useCrumbs(
    data
      ? [
          { label: data.workspace.name, to: `/w/${data.workspace.id}` },
          { label: data.file.name, to: `/f/${data.file.id}` },
          { label: `${T.draft}: ${data.draft.name}` },
        ]
      : null,
  );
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
  const { draft, file } = data;
  const active = draft.status === 'active';
  const hasChanges = draft.head_version_id !== draft.base_version_id;
  const openCr = data.cr?.status === 'open' ? data.cr : null;
  const discard = async (): Promise<void> => {
    if (
      !confirm(
        'Discard this draft? Its versions stay in the history but it can no longer be merged.',
      )
    ) {
      return;
    }
    try {
      await api(`/drafts/${draft.id}/close`, { body: {} });
      toast('ok', 'Draft discarded');
      navigate(`/f/${file.id}`);
    } catch (e) {
      toast('error', errorMessage(e));
    }
  };
  return (
    <div className="page">
      <div className="ph">
        <FileIcon kind={file.kind} />
        <div className="grow">
          <div className="title-row">
            <h1>{draft.name}</h1>
            <span className="pill draft">
              <GitBranch size={13} /> {T.draft}
              {active ? '' : ` · ${draft.status}`}
            </span>
          </div>
          <div className="sub">
            <span>
              Draft of <Link to={`/f/${file.id}`}>{file.name}</Link>
            </span>
            ·
            <span>
              started by <Person id={draft.created_by} withAvatar={false} />{' '}
              <Time iso={draft.created_at} /> from {T.main} version {data.base.number}
            </span>
          </div>
        </div>
        <div className="actions">
          <a className="btn" href={downloadUrl(data.head.id)} data-testid="download-latest">
            <Download size={15} /> Download latest
          </a>
          {active ? (
            <Link className="btn" to={`/d/${draft.id}/edit`} data-testid="edit-in-browser">
              <PencilLine size={15} /> Edit in browser
            </Link>
          ) : null}
          {active && !openCr ? (
            <button
              type="button"
              className="btn primary"
              disabled={!hasChanges}
              onClick={() => setAsking(true)}
              title={hasChanges ? '' : 'Add a version first'}
              data-testid="ask-review"
            >
              <GitPullRequest size={15} /> {T.openChangeRequest}
            </button>
          ) : null}
          {openCr ? (
            <Link className="btn primary" to={`/cr/${openCr.id}`}>
              <GitPullRequest size={15} /> View {T.changeRequest.toLowerCase()} #{openCr.number}
            </Link>
          ) : null}
        </div>
      </div>

      {data.cr && data.cr.status !== 'open' ? <ClosedRequestBanner cr={data.cr} /> : null}
      {active && data.mainMoved ? (
        <div className="banner warn mb">
          <Info size={16} />
          <div>
            {T.main} has moved on since this draft started (now version {data.mainVersion.number}).
            That is fine: when this is merged, both sets of changes are combined, and anything that
            clashes is shown for a decision.
          </div>
        </div>
      ) : null}

      <div className="grid-2">
        <div className="col gap-lg">
          <ImpactPanel
            impact={data.impact}
            linkFor={data.cr ? changeLink(data.cr.id) : undefined}
          />
          <ChangesCard data={data} hasChanges={hasChanges} />
          {active ? <UploadCard draftId={draft.id} kind={file.kind} onDone={reload} /> : null}
        </div>
        <div className="col">
          <VersionsCard versions={data.versions} base={data.base} />
          {active && !openCr ? (
            <button type="button" className="btn danger sm" onClick={discard}>
              <Trash2 size={13} /> Discard draft
            </button>
          ) : null}
        </div>
      </div>
      {asking ? (
        <AskReviewModal draft={draft} file={file} onClose={() => setAsking(false)} />
      ) : null}
    </div>
  );
}

function ClosedRequestBanner({ cr }: { cr: ChangeRequestRecord }): ReactElement {
  return (
    <div className="banner info mb">
      <Info size={16} />
      <div>
        This draft’s {T.changeRequest.toLowerCase()} <Link to={`/cr/${cr.id}`}>#{cr.number}</Link>{' '}
        is <b>{cr.status}</b>.
      </div>
    </div>
  );
}

function ChangesCard({
  data,
  hasChanges,
}: {
  data: DraftPageData;
  hasChanges: boolean;
}): ReactElement {
  return (
    <div className="card">
      <div className="card-h">
        <h3 className="grow">Changes in this draft</h3>
        {hasChanges ? (
          <Link className="btn sm" to={`/v/${data.head.id}?compare=${data.base.id}`}>
            <GitCompare size={13} /> Compare with starting point
          </Link>
        ) : null}
      </div>
      <div className="card-b">
        {hasChanges ? (
          <div className="bold" data-testid="draft-summary">
            {data.summary}
          </div>
        ) : (
          <div className="muted">No changes yet. Upload an edited file or edit in the browser.</div>
        )}
        {hasChanges && data.counts ? (
          <div className="mt-sm">
            <KindChips kind={data.file.kind} counts={data.counts} compact testId="draft-kinds" />
          </div>
        ) : null}
        <div className="small muted mt-sm">
          Compared with {T.main} version {data.base.number}, the {T.startingPoint} of this draft.
        </div>
      </div>
    </div>
  );
}

function VersionsCard({
  versions,
  base,
}: {
  versions: VersionView[];
  base: VersionView;
}): ReactElement {
  const { users } = useSession();
  return (
    <div className="card">
      <div className="card-h">
        <h3>{T.versions} in this draft</h3>
      </div>
      <div className="list">
        {versions.length === 0 ? <div className="empty small">None yet</div> : null}
        {versions.map((v) => (
          <div key={v.id} className="list-item" style={{ alignItems: 'flex-start' }}>
            <Avatar user={users[v.author_id]} size="sm" />
            <div className="grow" style={{ minWidth: 0 }}>
              <div className="small">
                <b>Draft version {v.number}</b>{' '}
                <span className="muted">
                  · {v.source === 'editor' ? 'edited in browser' : 'uploaded'}
                </span>
              </div>
              <div className="small mt-sm">{v.message}</div>
              <div className="tiny muted mt-sm">
                <Time iso={v.created_at} /> · {fmtBytes(v.size)}
              </div>
              {v.write_mode === 'rebuild' ? (
                <div className="tiny warn-text mt-sm">
                  Saved by rebuilding the file: charts, pivot tables, images or macros may have been
                  lost.
                </div>
              ) : null}
            </div>
            <a className="btn sm ghost" href={downloadUrl(v.id)} title="Download">
              <Download size={13} />
            </a>
          </div>
        ))}
        <div className="list-item small muted">
          <GitBranch size={14} /> Started from {T.main} version {base.number}
        </div>
      </div>
    </div>
  );
}

function UploadCard({
  draftId,
  kind,
  onDone,
}: {
  draftId: number;
  kind: FileKind;
  onDone: () => void;
}): ReactElement {
  const toast = useToast();
  const [file, setFile] = useState<File | null>(null);
  const [message, setMessage] = useState('');
  const [busy, setBusy] = useState(false);
  const submit = async (): Promise<void> => {
    if (!file) return;
    setBusy(true);
    const form = new FormData();
    form.append('file', file);
    form.append('message', message);
    try {
      await api(`/drafts/${draftId}/versions`, { form });
      toast('ok', 'New version added to the draft');
      setFile(null);
      setMessage('');
      onDone();
    } catch (e) {
      toast('error', errorMessage(e));
    } finally {
      setBusy(false);
    }
  };
  return (
    <div className="card">
      <div className="card-h">
        <Upload size={16} />
        <h3 className="grow">{T.addVersion}</h3>
      </div>
      <div className="card-b col" style={{ gap: 12 }}>
        <div className="small muted">
          Download the latest version, edit it in {kind === 'xlsx' ? 'Excel' : 'Word'} as usual,
          then upload it here.
        </div>
        <FileDrop
          accept={kind === 'xlsx' ? '.xlsx' : '.docx'}
          inputTestId="upload-input"
          onFiles={(files) => setFile(files[0] ?? null)}
        >
          <Upload size={20} />
          <div className="mt-sm">
            {file ? (
              <b>{file.name}</b>
            ) : (
              <>
                Drop your edited {kind === 'xlsx' ? 'workbook (.xlsx)' : 'document (.docx)'} here,
                or click to choose
              </>
            )}
          </div>
        </FileDrop>
        <label className="field">
          What did you change?
          <input
            className="input"
            value={message}
            onChange={(e) => setMessage(e.target.value)}
            placeholder="e.g. Updated opex to the 2027 budget"
            data-testid="upload-message"
          />
        </label>
        <div className="row">
          <a
            className="small row"
            style={{ gap: 5 }}
            href={`/api/drafts/${draftId}/sample-edit`}
            title="Demo helper: a copy of the latest version with a few realistic edits, as if edited in Office"
          >
            <Wand2 size={13} /> Demo: download a sample edited copy
          </a>
          <span className="grow" />
          <button
            type="button"
            className="btn primary"
            disabled={!file || busy}
            onClick={submit}
            data-testid="upload-submit"
          >
            <Upload size={15} /> {busy ? 'Uploading…' : 'Upload version'}
          </button>
        </div>
      </div>
    </div>
  );
}

function AskReviewModal({
  draft,
  file,
  onClose,
}: {
  draft: DraftRecord;
  file: FileRecord;
  onClose: () => void;
}): ReactElement {
  const { boot, userId } = useSession();
  const navigate = useNavigate();
  const toast = useToast();
  const [title, setTitle] = useState(draft.name);
  const [description, setDescription] = useState('');
  const others = (boot?.users ?? []).filter((u) => u.id !== userId);
  const [reviewers, setReviewers] = useState<string[]>(() =>
    others.filter((u) => u.id === SUGGESTED_REVIEWER[file.kind]).map((u) => u.id),
  );
  const [busy, setBusy] = useState(false);
  const toggleReviewer = (reviewerId: string, on: boolean): void =>
    setReviewers((current) =>
      on ? [...current, reviewerId] : current.filter((r) => r !== reviewerId),
    );
  const submit = async (): Promise<void> => {
    setBusy(true);
    try {
      const cr = await api<ChangeRequestRecord>(`/drafts/${draft.id}/change-request`, {
        body: { title, description, reviewers },
      });
      toast('ok', `${T.changeRequest} #${cr.number} opened`);
      navigate(`/cr/${cr.id}`);
    } catch (e) {
      toast('error', errorMessage(e));
      setBusy(false);
    }
  };
  return (
    <Modal
      title={T.openChangeRequest}
      onClose={onClose}
      width={600}
      footer={
        <>
          <button type="button" className="btn" onClick={onClose}>
            Cancel
          </button>
          <button
            type="button"
            className="btn primary"
            disabled={!title.trim() || busy}
            onClick={submit}
            data-testid="open-cr"
          >
            <GitPullRequest size={15} /> Open {T.changeRequest.toLowerCase()}
          </button>
        </>
      }
    >
      <label className="field">
        Title
        <input
          className="input"
          value={title}
          onChange={(e) => setTitle(e.target.value)}
          data-testid="cr-title"
        />
      </label>
      <label className="field">
        Description{' '}
        <span className="hint">Why are you making this change? What should reviewers look at?</span>
        <textarea
          className="textarea"
          value={description}
          onChange={(e) => setDescription(e.target.value)}
          data-testid="cr-description"
        />
      </label>
      <div className="field">
        Reviewers
        <div className="col" style={{ gap: 6, marginTop: 4 }}>
          {others.map((u) => (
            <label key={u.id} className="toggle" style={{ fontSize: 13.5 }}>
              <input
                type="checkbox"
                checked={reviewers.includes(u.id)}
                onChange={(e) => toggleReviewer(u.id, e.target.checked)}
                data-testid={`reviewer-${u.id}`}
              />
              <Avatar user={u} size="sm" /> {u.name} <span className="muted">· {u.title}</span>
            </label>
          ))}
        </div>
      </div>
      <div className="small muted">
        Checks run automatically when the request opens and on every new version.
      </div>
    </Modal>
  );
}
