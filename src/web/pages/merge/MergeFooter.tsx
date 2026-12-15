/** The bar that stays at the foot of the merge page: how many conflicts are decided, and merging. */
import { useState, type ReactElement } from 'react';
import { AlertTriangle, CheckCircle2, GitMerge } from 'lucide-react';
import { MergeLosses } from '../../components/MergeLosses';
import { BusyButton } from '../../components/BusyButton';

export function MergeFooter({
  decided,
  total,
  note,
  notices,
  notCarried,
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
  /** what the merge simplifies or cannot keep, repeated here where the decision to merge is made */
  notices: readonly string[];
  /** what the merge would not carry (the preview's `notCarried`), said before merging */
  notCarried: readonly string[] | null;
  /** how many `notCarried` holds in all, when the preview says */
  notCarriedCount?: number;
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
  // said when Merge is pressed while held; the count makes the same words heard again
  const [why, setWhy] = useState({ words: '', times: 0 });
  return (
    <div className="card merge-footer" data-testid="merge-footer">
      {notices.length ? (
        <ul className="card-b merge-notices small" aria-label="Before you merge">
          {notices.map((notice) => (
            <li key={notice}>{notice}</li>
          ))}
        </ul>
      ) : null}
      {notCarried?.length ? (
        <div className="card-b">
          <MergeLosses notCarried={notCarried} notCarriedCount={notCarriedCount} merged={false} />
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
          onHeldPress={() => setWhy((was) => ({ words: heldWhy, times: was.times + 1 }))}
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
        {why.words ? `${why.words}${why.times % 2 ? '' : '\u00a0'}` : ''}
      </output>
    </div>
  );
}
