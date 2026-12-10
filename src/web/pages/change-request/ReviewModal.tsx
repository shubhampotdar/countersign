/** Submitting a review: approve, or request changes (which needs a note saying what). */
import { useState, type ReactElement } from 'react';
import { Check } from 'lucide-react';
import { T } from '../../../shared/glossary';
import { review } from '../../../shared/api/change-requests';
import type { ConflictReason } from '../../../shared/api/common';
import { call } from '../../api/call';
import { conflictReason } from '../../api/client';
import { useAction } from '../../api/hooks';
import { Modal } from '../../components/Modal';
import { useToast } from '../../toast';

export type ReviewState = 'approved' | 'changes_requested';

export function ReviewModal({
  crId,
  versionId,
  initial,
  onClose,
  onDone,
}: {
  crId: number;
  /** the draft version on screen: a newer one arriving meanwhile makes the server refuse (409) */
  versionId: number;
  initial: ReviewState;
  onClose: () => void;
  onDone: () => void;
}): ReactElement {
  const toast = useToast();
  const { busy, failure, run } = useAction({ inDialog: true });
  const [state, setState] = useState(initial);
  const [body, setBody] = useState('');
  // refused as out of date (a newer draft version, or the request closed meanwhile): the server's
  // words say which, and the page is loaded again from here
  const [outdated, setOutdated] = useState<ConflictReason | null>(null);
  const approving = state === 'approved';
  const submit = (): Promise<boolean> =>
    run(
      async () => {
        await call(review, { params: { id: crId }, body: { state, body, versionId } });
        toast('ok', approving ? 'Approved' : 'Changes requested');
        onDone();
      },
      (error) => {
        if (error.status === 409) setOutdated(conflictReason(error) ?? 'other');
        return false;
      },
    );
  return (
    <Modal
      title="Submit your review"
      onClose={onClose}
      busy={busy}
      failure={failure}
      onSubmit={() => void submit()}
      footer={
        <>
          <button type="button" className="btn" onClick={onClose} disabled={busy}>
            Cancel
          </button>
          {outdated ? (
            <button
              type="button"
              className="btn primary"
              onClick={onDone}
              data-testid="review-reload"
            >
              {outdated === 'head_moved' ? 'Show the newer version' : 'Load the page again'}
            </button>
          ) : (
            <button
              type="submit"
              className={`btn ${approving ? 'ok' : 'primary'}`}
              disabled={busy || (!approving && !body.trim())}
              data-testid="submit-review"
            >
              {approving ? (
                <>
                  <Check size={15} /> Approve
                </>
              ) : (
                'Request changes'
              )}
            </button>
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
      <textarea
        className="textarea"
        placeholder={approving ? 'Optional note' : 'What needs to change?'}
        aria-label="Review note"
        value={body}
        onChange={(e) => setBody(e.target.value)}
        data-autofocus
        data-testid="review-body"
      />
    </Modal>
  );
}
