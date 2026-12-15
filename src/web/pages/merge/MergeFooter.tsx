/** The bar that stays at the foot of the merge page: how many conflicts are decided, and merging. */
import type { ReactElement } from 'react';
import { AlertTriangle, CheckCircle2, GitMerge } from 'lucide-react';
import { MergeLosses } from '../../components/MergeLosses';
import { BusyButton } from '../../components/BusyButton';

export function MergeFooter({
  decided,
  total,
  note,
  notices,
  notCarried,
  canMerge,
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
  canMerge: boolean;
  busy: boolean;
  /** the merge's outcome is not known yet and is being asked for again */
  stillWorking: boolean;
  onMerge: () => void;
}): ReactElement {
  return (
    <div
      className="card"
      style={{ position: 'sticky', bottom: 12, boxShadow: 'var(--shadow-lg)' }}
      data-testid="merge-footer"
    >
      {notices.length ? (
        <ul className="card-b merge-notices small" aria-label="Before you merge">
          {notices.map((notice) => (
            <li key={notice}>{notice}</li>
          ))}
        </ul>
      ) : null}
      {notCarried?.length ? (
        <div className="card-b">
          <MergeLosses notCarried={notCarried} merged={false} />
        </div>
      ) : null}
      <div className="card-b row">
        {decided === total ? (
          <CheckCircle2 size={18} color="var(--ok)" />
        ) : (
          <AlertTriangle size={18} color="#d4a72c" />
        )}
        <b data-testid="decided-count" aria-live="polite">
          {decided} of {total} decided
        </b>
        <span className="grow small muted">{note}</span>
        <BusyButton
          type="button"
          className="btn merge lg"
          busy={busy}
          disabled={!canMerge}
          onClick={onMerge}
          data-testid="complete-merge"
        >
          <GitMerge size={16} />{' '}
          {busy ? (stillWorking ? 'Still merging…' : 'Merging…') : 'Complete merge'}
        </BusyButton>
      </div>
    </div>
  );
}
