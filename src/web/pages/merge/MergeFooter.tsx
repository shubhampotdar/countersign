/**
 * The bar that stays at the foot of the merge page: how many conflicts are decided, merging, and
 * one line for each list to read before merging, linked to it in the page. It never holds the
 * lists: it stays in view, so a long one would cover the page.
 */
import { useState, type ReactElement } from 'react';
import { AlertTriangle, CheckCircle2, GitMerge } from 'lucide-react';
import { BusyButton } from '../../components/BusyButton';
import { plural } from '../../format';
import { InPageLink } from '../../components/InPageLink';

/** Where the lists the footer points at are on the merge page. */
export const NOTICES_ID = 'merge-notices';
export const NOT_CARRIED_ID = 'merge-not-carried-list';

export function MergeFooter({
  decided,
  total,
  note,
  noticeCount,
  notCarriedCount,
  canMerge,
  waiting = false,
  heldWhy = '',
  busy,
  stillWorking,
  onMerge,
}: {
  decided: number;
  total: number;
  /** what still blocks the merge, or what merging will do */
  note: string;
  /** how many things the merge simplifies or cannot keep, listed at the top of the page */
  noticeCount: number;
  /** how many things the merge would not carry (the engine's total), listed in the page; null for none */
  notCarriedCount: number | null;
  canMerge: boolean;
  /** every conflict is decided and the merged file is being checked for those decisions */
  waiting?: boolean;
  /** why Merge is held, said when it is pressed meanwhile */
  heldWhy?: string;
  busy: boolean;
  /** the merge's outcome is not known yet and is being asked for again */
  stillWorking: boolean;
  onMerge: () => void;
}): ReactElement {
  // once Merge is pressed while held, why it waits is said, and kept to the state as it changes
  // (never words left over from before); gone once it can go. The count makes a repeat heard again
  const [presses, setPresses] = useState(0);
  if (canMerge && presses > 0) setPresses(0);
  const why = !canMerge && presses > 0 ? heldWhy : '';
  return (
    <div className="card merge-footer" data-testid="merge-footer">
      {noticeCount > 0 || notCarriedCount ? (
        <div className="card-b small merge-notices">
          {noticeCount > 0 ? (
            <div data-testid="footer-notices">
              {plural(noticeCount, 'thing')} to know before merging:{' '}
              <InPageLink to={NOTICES_ID}>
                see {noticeCount === 1 ? 'it' : 'them'} at the top
              </InPageLink>
              .
            </div>
          ) : null}
          {notCarriedCount ? (
            <div data-testid="footer-not-carried">
              {plural(notCarriedCount, 'thing')} would not be carried:{' '}
              <InPageLink to={NOT_CARRIED_ID}>see the list</InPageLink>.
            </div>
          ) : null}
        </div>
      ) : null}
      <div className="card-b row">
        {decided === total ? (
          <CheckCircle2 size={18} color="var(--ok)" />
        ) : (
          <AlertTriangle size={18} color="var(--warn-solid)" />
        )}
        <b data-testid="decided-count" aria-live="polite">
          {decided} of {total} decided
        </b>
        <span className="grow small muted merge-note" data-testid="merge-note">
          {note}
        </span>
        <BusyButton
          type="button"
          className="btn merge lg"
          busy={busy}
          // held rather than disabled: it stays in the tab order, and a press says why it waits
          held={!canMerge}
          onHeldPress={() => setPresses((was) => was + 1)}
          onClick={onMerge}
          data-testid="complete-merge"
        >
          <GitMerge size={16} />{' '}
          {busy
            ? stillWorking
              ? 'Still merging…'
              : 'Merging…'
            : waiting
              ? 'Checking the merged file…'
              : 'Complete merge'}
        </BusyButton>
      </div>
      <output className="card-b small muted merge-held-why" data-testid="merge-held-why">
        {why ? `${why}${presses % 2 ? '' : '\u00a0'}` : ''}
      </output>
    </div>
  );
}
