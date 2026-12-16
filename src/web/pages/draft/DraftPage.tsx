/**
 * A draft: its changes against the starting point, its versions, uploading a
 * new version, and opening a change request for review.
 */
import { useState, type ReactElement } from 'react';
import { Link, useNavigate, useParams } from 'react-router-dom';
import { Download, GitBranch, GitPullRequest, Info, PencilLine, Trash2 } from 'lucide-react';
import { closeDraft, getDraft, listDraftVersions } from '../../../shared/api/drafts';
import { T } from '../../../shared/glossary';
import { can } from '../../access';
import { call } from '../../api/call';
import { conflictReason } from '../../api/client';
import { Notices } from '../../components/Notices';
import { RoleNote } from '../../components/RoleNote';
import { takeLostFocus } from '../../components/focus-landing';
import { useAction, useApi } from '../../api/hooks';
import { useRest } from '../../api/useRest';
import { MoreButton } from '../../components/MoreButton';
import { ConfirmDialog } from '../../components/ConfirmDialog';
import { ImpactPanel, changeLink } from '../../components/Impact';
import { PageState, ReloadFailed } from '../../components/states';
import { FileIcon, Person, Time } from '../../components/ui';
import { useCrumbs } from '../../crumbs';
import { useToast } from '../../toast';
import { AskReviewModal } from './AskReviewModal';
import { ChangesCard, ClosedRequestBanner } from './ChangesCard';
import { UploadCard } from './UploadCard';
import { VersionsCard } from './VersionsCard';
import { KeptForClosedDraft } from '../editor/closed-draft-edits';
import { VersionDownload } from '../../components/DownloadButton';
import { KnownPeople } from '../../people';

export function DraftPage(): ReactElement {
  const { id } = useParams();
  const { data, error, reload } = useApi(getDraft, id ? { params: { id } } : null);
  const versions = useRest(
    listDraftVersions,
    id ? { params: { id } } : null,
    data ? { items: data.versions, nextCursor: data.versionsNextCursor } : null,
  );
  const [asking, setAsking] = useState(false);
  /** an upload refused because the draft closed meanwhile, in the server's words */
  const [uploadRefused, setUploadRefused] = useState<string | null>(null);
  const [discarding, setDiscarding] = useState(false);
  const toast = useToast();
  const navigate = useNavigate();
  const discardAction = useAction({ inDialog: true });
  useCrumbs(
    data
      ? [
          { label: data.workspace.name, to: `/w/${data.workspace.id}` },
          { label: data.file.name, to: `/f/${data.file.id}` },
          { label: `${T.draft}: ${data.draft.name}` },
        ]
      : null,
  );
  if (!data) return <PageState error={error} onRetry={reload} />;
  const { draft, file } = data;
  const active = draft.status === 'active';
  // the server says whether this draft is yours to change, or you may manage others'
  const changeable = active && can(data.access, 'contribute');
  const hasChanges = draft.headVersionId !== draft.baseVersionId;
  const openCr = data.cr?.status === 'open' ? data.cr : null;
  const discard = async (): Promise<void> => {
    await discardAction.run(
      async () => {
        await call(closeDraft, { params: { id: draft.id } });
        toast('ok', 'Draft discarded');
        navigate(`/f/${file.id}`);
      },
      (refused) => {
        // merged or closed meanwhile: the server's words, and the draft as it is now
        if (conflictReason(refused) !== 'draft_not_active') return false;
        toast('error', refused.message);
        setDiscarding(false);
        reload();
        return true;
      },
    );
  };
  return (
    // the people this page's data names, for every name shown on it
    <KnownPeople users={{ ...data.users, ...versions.users }}>
      <div className="page">
        <ReloadFailed error={error} onRetry={reload} />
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
                started by <Person id={draft.createdBy} withAvatar={false} />{' '}
                <Time iso={draft.createdAt} /> from {T.main} version {data.base.number}
              </span>
            </div>
          </div>
          <div className="actions">
            <VersionDownload
              version={data.head}
              fileName={file.name}
              testId="download-latest"
              icon={<Download size={15} />}
              words="Download latest"
            />
            {changeable ? (
              <Link className="btn" to={`/d/${draft.id}/edit`} data-testid="edit-in-browser">
                <PencilLine size={15} /> Edit in browser
              </Link>
            ) : null}
            {changeable && !openCr ? (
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

        {active ? <RoleNote access={data.access} relevant={['contribute']} /> : null}
        {active ? null : (
          // where focus lands when the draft closed under the person's hands (an upload refused)
          <div
            className="banner info mb"
            data-testid="draft-not-active"
            tabIndex={-1}
            ref={takeLostFocus}
          >
            <Info size={16} />
            <div>
              {uploadRefused ? `${uploadRefused} Your file was not uploaded. ` : ''}This draft is{' '}
              {draft.status}: nothing more can be added to it.
            </div>
          </div>
        )}
        {/* edits this browser keeps for it can no longer be saved: said where the draft is looked for */}
        {active ? null : (
          <KeptForClosedDraft draftId={draft.id} draftName={draft.name} kind={file.kind} />
        )}
        {data.cr && data.cr.status !== 'open' ? <ClosedRequestBanner cr={data.cr} /> : null}
        {/* what the newest version's file says of itself (values that may be out of date) */}
        <Notices notices={data.head.notices} className="mb" />
        {active && data.mainMoved ? (
          <div className="banner warn mb">
            <Info size={16} />
            <div>
              {T.main} has moved on since this draft started (now version {data.mainVersion.number}
              ). That is fine: when this is merged, both sets of changes are combined, and anything
              that clashes is shown for a decision.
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
            {changeable ? (
              <UploadCard
                draftId={draft.id}
                headVersionId={data.head.id}
                kind={file.kind}
                fileName={file.name}
                onDone={reload}
                onDraftClosed={setUploadRefused}
              />
            ) : null}
          </div>
          <div className="col">
            <VersionsCard
              versions={versions.items ?? data.versions}
              base={data.base}
              fileName={file.name}
              more={
                <MoreButton
                  more={versions.more}
                  busy={versions.loadingMore}
                  error={versions.error}
                />
              }
            />
            {changeable && !openCr ? (
              <button type="button" className="btn danger sm" onClick={() => setDiscarding(true)}>
                <Trash2 size={13} /> Discard draft
              </button>
            ) : null}
          </div>
        </div>
        {asking ? (
          <AskReviewModal
            draft={draft}
            file={file}
            onClose={() => setAsking(false)}
            // the dialog stays open, saying why it was refused; the page behind shows what changed
            onStale={reload}
          />
        ) : null}
        {discarding ? (
          <ConfirmDialog
            title="Discard this draft?"
            confirmLabel="Discard draft"
            busy={discardAction.busy}
            failure={discardAction.failure}
            onConfirm={() => void discard()}
            onCancel={() => setDiscarding(false)}
            testId="confirm-discard"
          >
            Its versions stay in the history, but it can no longer be merged.
          </ConfirmDialog>
        ) : null}
      </div>
    </KnownPeople>
  );
}
