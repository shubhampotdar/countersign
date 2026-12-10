/** Above the workbook diff: filter by kind, step through the changes, and show or hide recalculations. */
import type { ReactElement } from 'react';
import { ChevronLeft, ChevronRight, Eye, EyeOff } from 'lucide-react';
import type { WorkbookDiff } from '../../../engine/browser';
import type { KindKey } from '../../../shared/kinds';
import { KindFilter } from '../Kinds';
import { navPosText } from './items';

export function DiffToolbar({
  counts,
  active,
  onToggleKind,
  onAllKinds,
  position,
  stepCount,
  listsMore,
  onStep,
  showRecalc,
  onShowRecalc,
}: {
  counts: WorkbookDiff['counts'];
  active: ReadonlySet<KindKey>;
  onToggleKind: (kind: KindKey) => void;
  onAllKinds: () => void;
  /** the current change's place among the steps, as useChangeNavigation reports it */
  position: number;
  stepCount: number;
  /** whether the diff lists anything not stepped through: then none to step is not "no changes" */
  listsMore: boolean;
  onStep: (direction: 1 | -1) => void;
  showRecalc: boolean;
  onShowRecalc: (show: boolean) => void;
}): ReactElement {
  return (
    <div className="diff-toolbar">
      <KindFilter
        kind="xlsx"
        counts={counts}
        active={active}
        onToggle={onToggleKind}
        onAll={onAllKinds}
      />
      <span className="grow" />
      <div className="row nav-box" style={{ gap: 4 }}>
        <button
          type="button"
          className="btn sm"
          onClick={() => onStep(-1)}
          disabled={!stepCount}
          data-testid="nav-prev"
          title="Previous change (k)"
        >
          <ChevronLeft size={14} /> Previous
        </button>
        <span className="small muted nav-pos" data-testid="nav-pos">
          {navPosText(position, stepCount, listsMore)}
        </span>
        <button
          type="button"
          className="btn sm"
          onClick={() => onStep(1)}
          disabled={!stepCount}
          data-testid="nav-next"
          title="Next change (j)"
        >
          Next <ChevronRight size={14} />
        </button>
      </div>
      <label
        className="toggle"
        title="Recalculated cells only changed because something they depend on changed"
      >
        <input
          type="checkbox"
          checked={showRecalc}
          onChange={(e) => onShowRecalc(e.target.checked)}
        />
        {showRecalc ? <Eye size={14} /> : <EyeOff size={14} />} Highlight recalculated
      </label>
    </div>
  );
}
