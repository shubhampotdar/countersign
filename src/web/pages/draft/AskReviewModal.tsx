/**
 * Opening a change request for a draft: a title, why, and who should review it. Reviewers are
 * chosen from the workspace's members whose role lets them review.
 */
import { useEffect, useRef, useState, type ReactElement } from 'react';
import { useNavigate } from 'react-router-dom';
import { GitPullRequest } from 'lucide-react';
import type { FileKind } from '../../../engine/browser';
import { openChangeRequest } from '../../../shared/api/drafts';
import { listMembers } from '../../../shared/api/members';
import type { DraftRecord, FileRecord } from '../../../shared/api/records';
import { call } from '../../api/call';
import type { ApiError } from '../../api/client';
import { wayOut, type ConflictPlan } from '../../api/conflicts';
import { T } from '../../../shared/glossary';
import { useAction } from '../../api/hooks';
import { usePages } from '../../api/usePages';
import { Modal } from '../../components/Modal';
import { useKeptText } from '../../components/useKeptText';
import { KEPT } from '../../kept';
import { ErrorState } from '../../components/states';
import { Avatar } from '../../components/ui';
import { useSession } from '../../session';
import { MoreButton } from '../../components/MoreButton';
import { REVIEWING_ROLES } from '../workspace/settings/roles';
import { useToast } from '../../toast';
import { useRefusedHere } from '../../components/useRefusedHere';
import { NotKeptNote } from '../../components/NotKeptNote';
import { BusyButton } from '../../components/BusyButton';

/** Who the demo suggests as reviewer: General Counsel for documents, the VP for workbooks. */
const SUGGESTED_REVIEWER: Record<FileKind, string> = { docx: 'david', xlsx: 'elena' };

/** Any refusal of opening a request (one open already, the draft closed): the page loads again. */
const ON_CONFLICT: ConflictPlan<'load-again'> = {
  head_moved: 'load-again',
  main_moved: 'load-again',
  request_not_open: 'load-again',
  draft_not_active: 'load-again',
  copy_expired: 'load-again',
  merge_blocked: 'load-again',
  unresolved_conflicts: 'load-again',
  self_check_failed: 'load-again',
  already_exists: 'load-again',
  unchanged: 'load-again',
  webhook_inactive: 'load-again',
  changed_since_shown: 'load-again',
  in_progress: 'load-again',
  other: 'load-again',
};

export function AskReviewModal({
  draft,
  file,
  onClose,
  onStale,
}: {
  draft: DraftRecord;
  file: FileRecord;
  onClose: () => void;
  /** refused because the draft changed meanwhile (a request opened, the draft closed): load it again */
  onStale: () => void;
}): ReactElement {
  const { userId } = useSession();
  const navigate = useNavigate();
  const toast = useToast();
  // kept for this draft until the request opens: a refusal or a reload does not lose them
  const [title, setTitle] = useKeptText(KEPT.askReviewTitle(draft.id));
  // the draft's name to start from, once: a title the person cleared stays cleared
  const started = useRef(title !== '');
  useEffect(() => {
    if (started.current) return;
    started.current = true;
    setTitle(draft.name);
  }, [draft.name, setTitle]);
  const [description, setDescription] = useKeptText(KEPT.askReviewDescription(draft.id));
  const members = usePages(listMembers, { params: { id: file.workspaceId } });
  const others = (members.items ?? [])
    .filter((m) => REVIEWING_ROLES.has(m.role) && m.user.id !== userId)
    .map((m) => m.user);
  // until the person picks, the suggestion stands, once the members it may name have loaded
  const [picked, setPicked] = useState<string[] | null>(null);
  const reviewers =
    picked ?? others.filter((u) => u.id === SUGGESTED_REVIEWER[file.kind]).map((u) => u.id);
  const toggleReviewer = (reviewerId: string, on: boolean): void =>
    setPicked(on ? [...reviewers, reviewerId] : reviewers.filter((r) => r !== reviewerId));
  const { busy, failed, failure, run } = useAction({ inDialog: true });
  const refusedHere = useRefusedHere(
    JSON.stringify({ title, description, reviewers }),
    'ask-review-refused-here',
  );
  const submit = (): Promise<boolean> => {
    refusedHere.clear();
    return run(async () => {
      const cr = await call(openChangeRequest, {
        params: { id: draft.id },
        body: { title, description, reviewers },
      });
      setTitle('');
      setDescription('');
      toast('ok', `${T.changeRequest} #${cr.number} opened`);
      navigate(`/cr/${cr.id}`);
    }, stale);
  };
  // the draft page behind is out of date: the server's words stay here, beside the button, and
  // the page behind loads again to show it as it is now
  const stale = (error: ApiError): boolean => {
    if (wayOut(ON_CONFLICT, error) === null) return false;
    refusedHere.say(error);
    onStale();
    return true;
  };
  return (
    <Modal
      title={T.openChangeRequest}
      onClose={onClose}
      busy={busy}
      failure={failure}
      onSubmit={() => void submit()}
      width={600}
      footer={
        <>
          <BusyButton type="button" className="btn" onClick={onClose} busy={busy} failed={failed}>
            Cancel
          </BusyButton>
          <BusyButton
            type="submit"
            className="btn primary"
            busy={busy}
            failed={failed}
            disabled={!title.trim() || refusedHere.holds}
            data-testid="open-cr"
          >
            <GitPullRequest size={15} /> Open {T.changeRequest.toLowerCase()}
          </BusyButton>
        </>
      }
    >
      <NotKeptNote />
      <label className="field">
        Title
        <input
          className="input"
          value={title}
          onChange={(e) => setTitle(e.target.value)}
          data-autofocus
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
      <fieldset className="plain">
        <legend>Reviewers</legend>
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
          {members.error ? <ErrorState error={members.error} onRetry={members.reload} /> : null}
          <MoreButton more={members.more} busy={members.loadingMore} />
        </div>
      </fieldset>
      {refusedHere.banner}
      <div className="small muted">
        Checks run automatically when the request opens and on every new version.
      </div>
    </Modal>
  );
}
