/**
 * Turning the pages of a merge's conflicts: the preview shows CONFLICTS_PAGE of them at a time.
 * The buttons stay in the tab order at either end (held, saying why), and the page being fetched
 * is said in a live region; once it is in, the merge page moves the focus to its heading.
 */
import type { ReactElement } from 'react';
import { ChevronLeft, ChevronRight } from 'lucide-react';
import { CONFLICTS_PAGE } from '../../../shared/api/bounds';

/** "Conflicts 51–100 of 230" */
export function pageWords(from: number, shown: number, total: number): string {
  if (shown === 0) return `No conflicts here, of ${total}`;
  return `Conflicts ${from + 1}–${from + shown} of ${total}`;
}

export function ConflictPager({
  from,
  shown,
  total,
  turningTo,
  onTurn,
  place,
}: {
  /** the first conflict of the page shown, counted from 0 */
  from: number;
  /** how many the page shows */
  shown: number;
  total: number;
  /** the first conflict of the page being fetched, while it is */
  turningTo: number | null;
  onTurn: (from: number) => void;
  /** above or below the conflicts: each pager's controls are told apart */
  place: 'top' | 'bottom';
}): ReactElement {
  const before = from > 0;
  const after = from + shown < total;
  const turning = turningTo !== null;
  const button = (
    label: string,
    can: boolean,
    to: number,
    icon: ReactElement,
    testId: string,
  ): ReactElement => (
    <button
      type="button"
      className="btn sm"
      // held rather than disabled at either end: the focus stays where the person left it
      aria-disabled={!can || turning}
      onClick={() => {
        if (can && !turning) onTurn(to);
      }}
      data-testid={`${testId}-${place}`}
    >
      {icon}
      {label}
    </button>
  );
  return (
    <nav className="row conflict-pager mb" aria-label={`Pages of conflicts (${place})`}>
      {button(
        `Previous ${Math.min(CONFLICTS_PAGE, from) || CONFLICTS_PAGE}`,
        before,
        Math.max(0, from - CONFLICTS_PAGE),
        <ChevronLeft size={14} aria-hidden />,
        'conflicts-previous',
      )}
      <span className="grow small muted">{pageWords(from, shown, total)}</span>
      {button(
        // as many as are left past this page, not always a whole page
        `Next ${Math.min(CONFLICTS_PAGE, total - from - shown) || CONFLICTS_PAGE}`,
        after,
        from + CONFLICTS_PAGE,
        <ChevronRight size={14} aria-hidden />,
        'conflicts-next',
      )}
      {place === 'top' ? (
        <output className="sr-only" data-testid="conflicts-turning">
          {turning
            ? `Fetching ${pageWords(turningTo, Math.min(CONFLICTS_PAGE, total - turningTo), total)}…`
            : ''}
        </output>
      ) : null}
    </nav>
  );
}
