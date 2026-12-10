/** Above the document diff: the legend, the kinds of change, stepping, and how to show the page. */
import type { ReactElement } from 'react';
import { ChevronLeft, ChevronRight } from 'lucide-react';
import type { DocDiff } from '../../../engine/browser';
import { KindChips } from '../Kinds';
import { navPosText } from './items';

export type DocMode = 'inline' | 'sbs';

function Legend(): ReactElement {
  return (
    <div className="legend">
      <span>
        <ins className="w">inserted words</ins>
      </span>
      <span>
        <del className="w">deleted words</del>
      </span>
      <span>
        <i className="swatch ins" aria-hidden /> new paragraph
      </span>
      <span>
        <i className="swatch del" aria-hidden /> removed paragraph
      </span>
      <span>
        <i className="swatch move" aria-hidden /> moved paragraph
      </span>
    </div>
  );
}

export function DocToolbar({
  counts,
  position,
  stepCount,
  listsMore,
  onStep,
  onlyChanges,
  onOnlyChanges,
  mode,
  onMode,
}: {
  counts: DocDiff['counts'];
  position: number;
  stepCount: number;
  /** whether the diff lists anything not stepped through: then none to step is not "no changes" */
  listsMore: boolean;
  onStep: (direction: 1 | -1) => void;
  onlyChanges: boolean;
  onOnlyChanges: (only: boolean) => void;
  mode: DocMode;
  onMode: (mode: DocMode) => void;
}): ReactElement {
  return (
    <div className="row" style={{ flexWrap: 'wrap' }}>
      <Legend />
      <KindChips kind="docx" counts={counts} compact testId="doc-kinds" />
      <span className="grow" />
      <div className="row nav-box" style={{ gap: 4 }}>
        <button
          type="button"
          className="btn sm"
          onClick={() => onStep(-1)}
          disabled={!stepCount}
          data-testid="doc-nav-prev"
        >
          <ChevronLeft size={14} /> Previous
        </button>
        <span className="small muted nav-pos" data-testid="doc-nav-pos">
          {navPosText(position, stepCount, listsMore)}
        </span>
        <button
          type="button"
          className="btn sm"
          onClick={() => onStep(1)}
          disabled={!stepCount}
          data-testid="doc-nav-next"
        >
          Next <ChevronRight size={14} />
        </button>
      </div>
      <label className="toggle">
        <input
          type="checkbox"
          checked={onlyChanges}
          onChange={(e) => onOnlyChanges(e.target.checked)}
        />{' '}
        Only show changed paragraphs
      </label>
      <div className="seg">
        <button
          type="button"
          className={mode === 'inline' ? 'on' : ''}
          aria-pressed={mode === 'inline'}
          onClick={() => onMode('inline')}
          data-testid="mode-inline"
        >
          Redline
        </button>
        <button
          type="button"
          className={mode === 'sbs' ? 'on' : ''}
          aria-pressed={mode === 'sbs'}
          onClick={() => onMode('sbs')}
          data-testid="mode-sbs"
        >
          Side by side
        </button>
      </div>
    </div>
  );
}
