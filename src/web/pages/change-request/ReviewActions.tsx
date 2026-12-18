/**
 * The header's review buttons. The person's own approval of the version under review replaces
 * Approve; one the server does not count (they wrote part of the change) is said as such, with
 * the server's reason, never with the green approved mark.
 */
import { useId, type ReactElement } from 'react';
import { Check, CheckCircle2, CircleAlert, XCircle } from 'lucide-react';
import type { ReviewerState } from '../../../shared/api/change-requests';
import type { ReviewState } from './ReviewModal';
import { T } from '../../../shared/glossary';
import { takeLostFocus } from '../../components/focus-landing';

/**
 * Why the newest version's comparison is not on screen: still being made, paused by the server
 * for too many requests (429), or failed. Approve waits for it whichever, and says which.
 */
export type NotShown = 'comparing' | 'paused' | 'failed';

/** Beside the page's Approve. */
export const APPROVE_WAITS: Record<NotShown, string> = {
  comparing: 'Comparing versions… Approve once the changes are shown.',
  paused: 'The comparison is paused: too many requests. Approve once the changes are shown.',
  failed: 'The comparison could not be loaded. Approve once the changes are shown.',
};

/** In the review dialog, after "Approve once the changes are shown: ". */
export const APPROVE_HELD: Record<NotShown, string> = {
  comparing: 'the Changes tab is still comparing versions.',
  paused: "the Changes tab's comparison is paused, after too many requests.",
  failed: "the Changes tab's comparison could not be loaded.",
};

export function ReviewActions({
  myApproval,
  onReview,
  notShown = null,
}: {
  myApproval: ReviewerState | undefined;
  onReview: (state: ReviewState) => void;
  /** why the newest version's comparison is not on screen; null when it is (nothing to wait for) */
  notShown?: NotShown | null;
}): ReactElement {
  const comparing = notShown !== null;
  const version = myApproval?.versionNumber ? ` version ${myApproval.versionNumber}` : '';
  const waitsWhy = useId();
  return (
    <div className="actions" style={{ marginLeft: 0 }}>
      <button
        type="button"
        className="btn"
        onClick={() => onReview('changes_requested')}
        data-testid="request-changes"
      >
        <XCircle size={15} /> {T.requestChanges}
      </button>
      {myApproval && !myApproval.counts ? (
        <span
          className="you-approved not-counted"
          data-testid="approval-not-counted"
          // Approve goes once the approval is in: the mark in its place takes the focus it had
          ref={takeLostFocus}
          tabIndex={-1}
        >
          <CircleAlert size={15} aria-hidden />
          <span>
            Your approval of{version} does not count.
            {myApproval.notCountedReason ? (
              <span className="tiny"> {myApproval.notCountedReason}</span>
            ) : null}
          </span>
        </span>
      ) : myApproval ? (
        <output
          className="you-approved"
          data-testid="you-approved"
          title={`Your approval covers draft${version}`}
          aria-label={`You approved${version}`}
          // Approve goes once the approval is in: the mark in its place takes the focus it had
          ref={takeLostFocus}
          tabIndex={-1}
        >
          <CheckCircle2 size={15} aria-hidden /> You approved{version}
        </output>
      ) : (
        <>
          <button
            type="button"
            className="btn ok"
            onClick={() => onReview('approved')}
            data-testid="approve"
            disabled={comparing}
            aria-describedby={comparing ? waitsWhy : undefined}
          >
            <Check size={15} /> {T.approve}
          </button>
          {/* why it waits, in words beside it: a tooltip alone is not seen on touch or by keyboard */}
          {comparing ? (
            <span className="small muted" id={waitsWhy} data-testid="approve-waits">
              {notShown ? APPROVE_WAITS[notShown] : null}
            </span>
          ) : null}
        </>
      )}
    </div>
  );
}
