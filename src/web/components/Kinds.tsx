/** The kinds of change a diff contains, as chips to read and as toggles to filter by. */
import type { ReactElement } from 'react';
import type { FileKind } from '../../engine/browser';
import { kindChips, type DiffCountsLike, type KindKey } from '../../shared/kinds';

/** "4 formulas changed · 3 rows inserted · 1 sheet added": what a change request contains, at a glance. */
export function KindChips({
  kind,
  counts,
  compact,
  testId = 'kind-chips',
  hideRecalc,
}: {
  kind: FileKind;
  counts: DiffCountsLike | null | undefined;
  compact?: boolean;
  testId?: string;
  hideRecalc?: boolean;
}): ReactElement | null {
  const chips = kindChips(kind, counts).filter((c) => !(hideRecalc && c.key === 'recalc'));
  if (!chips.length) return null;
  return (
    <div className={`kinds ${compact ? 'compact' : ''}`} data-testid={testId}>
      {chips.map((c) => (
        <span key={c.key} className={`kchip t-${c.tone}`} data-kind={c.key} title={c.help}>
          <i className={`swatch ${c.tone}`} /> {c.text}
        </span>
      ))}
    </div>
  );
}

/** Toggle buttons for filtering a diff by kind. An empty selection shows everything. */
export function KindFilter({
  kind,
  counts,
  active,
  onToggle,
  onAll,
}: {
  kind: FileKind;
  counts: DiffCountsLike | null | undefined;
  active: ReadonlySet<KindKey>;
  onToggle: (key: KindKey) => void;
  onAll: () => void;
}): ReactElement {
  const chips = kindChips(kind, counts);
  const showingAll = active.size === 0;
  return (
    <fieldset className="kinds filter" data-testid="kind-filter" aria-label="Show changes of kind">
      <span className="small muted bold" style={{ marginRight: 2 }}>
        Show
      </span>
      <button
        type="button"
        className={`kchip toggle ${showingAll ? 'on' : ''}`}
        onClick={onAll}
        data-kind="all"
        aria-pressed={showingAll}
      >
        All
      </button>
      {chips.map((c) => (
        <button
          type="button"
          key={c.key}
          className={`kchip toggle t-${c.tone} ${active.has(c.key) ? 'on' : ''}`}
          data-kind={c.key}
          title={c.help}
          aria-pressed={active.has(c.key)}
          onClick={() => onToggle(c.key)}
        >
          <i className={`swatch ${c.tone}`} /> {c.text}
        </button>
      ))}
    </fieldset>
  );
}
