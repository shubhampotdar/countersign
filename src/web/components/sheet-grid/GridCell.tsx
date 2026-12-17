/** One cell of the grid: its value with its own formatting, under the diff's highlight. */
import { memo, type ReactElement } from 'react';
import type { AxisEntry, CellChange, SheetModel } from '../../../engine/browser';
import { cellKey, type CellRange, type Selection } from './addresses';
import { cellAt } from './axis';
import { cellStyle, cellTitle, changeClass, inRange, styleOf } from './cell-look';

/**
 * A place marked in the merged file's preview: a conflict decided, or showing Main's for now, or
 * a paragraph combined from both sides' edits.
 */
export type DecisionMark = 'decided' | 'undecided' | 'combined';

/** What a decision mark says to a screen reader. */
export const DECISION_MARK_WORDS: Record<DecisionMark, string> = {
  decided: ' (your decision)',
  undecided: ' (not decided yet: Main’s for now)',
  // a document's paragraph the merge put both sides' edits in (the merge page lists them)
  combined: ' (holds both sides’ edits)',
};

/** How a cell came to be selected; the editor starts typing only after a click. */
export type SelectedBy = 'pointer' | 'keyboard';

export interface CellLayers {
  before?: SheetModel;
  after?: SheetModel;
  changes?: Map<string, CellChange>;
  /** cells with a comment */
  marks?: Set<string>;
  /** cells of a conflict in the merged file's preview (MergedFilePreview), decided or not yet */
  decisionMarks?: ReadonlyMap<string, DecisionMark>;
  /** text typed in the editor, by cell key */
  edited?: ReadonlyMap<string, string>;
  /** when a filter is on: whether a changed cell keeps its highlight */
  highlight?: (change: CellChange) => boolean;
  runRange?: CellRange | null;
}

export const GridCell = memo(function GridCell({
  rowEntry,
  colEntry,
  ri,
  ci,
  rowTint,
  layers,
  selected,
  inSelection = false,
  tabbable,
  onSelect,
}: {
  rowEntry: AxisEntry;
  colEntry: AxisEntry;
  /** the row's and column's places in the grid, for moving from the keyboard */
  ri: number;
  ci: number;
  /** the row's own tint class ('r-ins', 'r-del' or '') */
  rowTint: string;
  layers: CellLayers;
  selected: boolean;
  /** in a range widened from the selected cell (Shift), the selected cell aside */
  inSelection?: boolean;
  /** the one cell the Tab key reaches */
  tabbable: boolean;
  onSelect?: (selection: Selection, by: SelectedBy) => void;
}): ReactElement {
  const at = cellAt(rowEntry, colEntry);
  if (!at) return <td aria-hidden />;
  const { r, c, side } = at;
  const useOld = side === 'old';
  const sheet = useOld ? layers.before : layers.after;
  const key = cellKey(r, c);
  const cell = sheet?.cells[key];
  const { cls, style } = styleOf(cell);
  // a column tint only where the row itself is unchanged; inserted and deleted rows carry their own
  let columnTint = '';
  if (!useOld && rowEntry.status === 'same' && colEntry.status === 'inserted') columnTint = 'k-ins';
  if (useOld && rowEntry.status === 'same' && colEntry.status === 'deleted') columnTint = 'k-del';
  const change = useOld ? undefined : layers.changes?.get(key);
  const editedText = useOld ? undefined : layers.edited?.get(key);
  const highlightClass = changeClass(editedText, change, layers.highlight);
  const tinted = Boolean(columnTint || rowTint);
  const ownFill = !highlightClass && tinted && style.background;
  const hasMark = !useOld && layers.marks?.has(key);
  const decision = useOld ? undefined : layers.decisionMarks?.get(key);
  const classes = [
    cls,
    columnTint,
    highlightClass,
    selected ? 'sel' : '',
    inSelection ? 'in-sel' : '',
    !useOld && inRange(layers.runRange, r, c) ? 'in-run' : '',
    ownFill ? 'own-fill' : '',
    cell?.stale ? 'stale' : '',
    decision ?? '',
  ].join(' ');
  return (
    <td
      data-k={`${side}:${r}:${c}`}
      data-ri={ri}
      data-ci={ci}
      aria-colindex={ci + 2}
      aria-selected={selected || inSelection}
      tabIndex={tabbable ? 0 : -1}
      className={classes}
      style={cellStyle(style, Boolean(highlightClass), tinted)}
      title={cellTitle(change, cell)}
      onClick={() => onSelect?.(at, 'pointer')}
    >
      {editedText ?? cell?.text ?? ''}
      {cell?.stale ? <span className="sr-only"> (not recalculated)</span> : null}
      {decision ? <span className="sr-only">{DECISION_MARK_WORDS[decision]}</span> : null}
      {hasMark ? (
        <span className="cmark">
          <span className="sr-only"> (has comments)</span>
        </span>
      ) : null}
    </td>
  );
});
