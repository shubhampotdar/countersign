/** Submitting a review: approve, or request changes (which needs a note saying what). */
import { useId, useState, type ReactElement } from 'react';
import { Check } from 'lucide-react';
import { T } from '../../../shared/glossary';
import { review } from '../../../shared/api/change-requests';
import { call } from '../../api/call';
import { wayOut, type ConflictPlan } from '../../api/conflicts';
import { useAction } from '../../api/hooks';
import { usePause } from '../../components/usePause';
import { useKeptText } from '../../components/useKeptText';
import { KEPT } from '../../kept';
import { Modal } from '../../components/Modal';
import { useToast } from '../../toast';
import { takeLostFocus } from '../../components/focus-landing';
import { NotKeptNote } from '../../components/NotKeptNote';
import { BusyButton } from '../../components/BusyButton';

export type ReviewState = 'approved' | 'changes_requested';

/**
 * A review refused because the request changed under it: the dialog keeps the server's words and
 * offers only to see the request as it is now, never to send the same review again.
 */
const ON_CONFLICT: ConflictPlan<'newer' | 'load-again'> = {
  head_moved: 'newer',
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

export function ReviewModal({
  crId,
  versionId,
  newest = versionId,
  heldWhy = 'the Changes tab is still comparing versions.',
  initial,
  onClose,
  onDone,
}: {
  crId: number;
  /**
   * the draft version whose comparison is on screen, null while it is still being compared: only it
   * is approved, never the newest in its place (a newer one arriving meanwhile makes the server
   * refuse, 409)
   */
  versionId: number | null;
  /** the draft's newest version, which changes are requested of when none is on screen yet */
  newest?: number | null;
  /** why no comparison is on screen, after "Approve once the changes are shown: " */
  heldWhy?: string;
  initial: ReviewState;
  onClose: () => void;
  onDone: () => void;
}): ReactElement {
  const toast = useToast();
  const { busy, failed, failure, run } = useAction({ inDialog: true });
  const [state, setState] = useState(initial);
  // the review is of the version on screen when the dialog opened, even if the page loads again;
  // opened while it was still being compared, of the version whose comparison then comes
  const [shown, setShown] = useState(versionId);
  if (shown === null && versionId !== null) setShown(versionId);
  const [newestAtOpen] = useState(newest);
  const heldId = useId();
  // refused for coming too fast: the dialog says until when, and the button waits
  const pause = usePause('review');
  // kept per request until sent: a refusal that closes the dialog (a newer version) loses nothing
  const [body, setBody] = useKeptText(KEPT.review(crId));
  // refused as out of date (a newer draft version, or the request closed meanwhile): the server's
  // words say which, and the page is loaded again from here
  const [outdated, setOutdated] = useState<'newer' | 'load-again' | null>(null);
  const approving = state === 'approved';
  const reviewedId = approving ? shown : (shown ?? newestAtOpen);
  // nothing compared on screen is nothing to approve: Approve waits for it
  const approveHeld = approving && shown === null;
  const submit = async (): Promise<boolean> => {
    if (reviewedId === null) return false;
    return run(
      async () => {
        await call(review, { params: { id: crId }, body: { state, body, versionId: reviewedId } });
        setBody('');
        toast('ok', approving ? 'Approved' : 'Changes requested');
        onDone();
      },
      (error) => {
        setOutdated(wayOut(ON_CONFLICT, error));
        pause.notice(error);
        return false;
      },
    );
  };
  return (
    <Modal
      title="Submit your review"
      onClose={onClose}
      busy={busy}
      failure={failure}
      onSubmit={() => void submit()}
      footer={
        <>
          <BusyButton type="button" className="btn" onClick={onClose} busy={busy} quiet>
            Cancel
          </BusyButton>
          {outdated ? (
            <button
              type="button"
              className="btn primary"
              onClick={onDone}
              ref={takeLostFocus}
              data-testid="review-reload"
            >
              {outdated === 'newer' ? 'Show the newer version' : 'Load the page again'}
            </button>
          ) : (
            <BusyButton
              type="submit"
              className={`btn ${approving ? 'ok' : 'primary'}`}
              busy={busy}
              failed={failed}
              disabled={pause.paused || approveHeld || (!approving && !body.trim())}
              aria-describedby={
                [pause.describedBy, approveHeld ? heldId : undefined].filter(Boolean).join(' ') ||
                undefined
              }
              data-testid="submit-review"
            >
              {approving ? (
                <>
                  <Check size={15} /> Approve
                </>
              ) : (
                'Request changes'
              )}
            </BusyButton>
          )}
        </>
      }
    >
      <div className="col" style={{ gap: 8 }} role="radiogroup" aria-label="Your review">
        <label className="toggle" style={{ fontSize: 14 }}>
          <input
            type="radio"
            name="review-state"
            checked={approving}
            onChange={() => setState('approved')}
          />{' '}
          <b>{T.approve}</b>{' '}
          <span className="muted">These changes can be merged into {T.main}.</span>
        </label>
        <label className="toggle" style={{ fontSize: 14 }}>
          <input
            type="radio"
            name="review-state"
            checked={!approving}
            onChange={() => setState('changes_requested')}
          />{' '}
          <b>{T.requestChanges}</b> <span className="muted">Blocks merging until addressed.</span>
        </label>
      </div>
      {approveHeld ? (
        <p className="small muted" id={heldId} data-testid="approve-held" style={{ margin: 0 }}>
          Approve once the changes are shown: {heldWhy}
        </p>
      ) : null}
      <NotKeptNote />
      <textarea
        className="textarea"
        placeholder={approving ? 'Optional note' : 'What needs to change?'}
        aria-label="Review note"
        value={body}
        onChange={(e) => setBody(e.target.value)}
        data-autofocus
        data-testid="review-body"
      />
      {pause.note}
    </Modal>
  );
}
