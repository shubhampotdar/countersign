/**
 * One worksheet drawn as a table, the way the diff, the version preview and
 * the editor show it: aligned rows and columns (inserted and deleted ones
 * marked), each changed cell tinted by kind, the selection outlined.
 *
 * Only the rows in view (and a few either side) are drawn, so a sheet of
 * thousands of rows opens as fast as a short one. The table is an ARIA grid:
 * one cell is in the Tab order, and the arrow keys, Home, End, Page Up and
 * Page Down move between cells and select them.
 */
import { useEffect, useMemo, useRef, useState, type KeyboardEvent, type ReactElement } from 'react';
import { useVirtualizer } from '@tanstack/react-virtual';
import type { AxisEntry } from '../../../engine/browser';
import { colLetters, type Selection } from './addresses';
import {
  COLUMN_TITLE,
  ROW_HEADER_PX,
  ROW_HEADER_WITH_TAG_PX,
  ROW_TITLE,
  axisKey,
  axisNumber,
  cellAt,
  columnClass,
  columnWidth,
  indexOnAxis,
  isSelectedAxis,
  rowClass,
} from './axis';
import { GridCell, type CellLayers, type SelectedBy } from './GridCell';
import { isMoveKey, nextPosition, type GridPosition } from './keyboard';
import { revealCell, scrollWithin } from './scroll';

/** A row's height in CSS pixels: 24 plus its bottom border, as styled in sheet-grid.css. */
const ROW_PX = 25;
/** The column-letter header row above the first row. */
const HEADER_PX = 25;
/** Rows drawn beyond each edge of the view, so a quick scroll does not show blank rows. */
const OVERSCAN_ROWS = 12;

interface GridProps extends CellLayers {
  rows: AxisEntry[];
  cols: AxisEntry[];
  selected?: Selection | null;
  onSelect?: (selection: Selection, by: SelectedBy) => void;
  /** Enter on a cell: the editor starts typing into it */
  onActivate?: (selection: Selection) => void;
  hideRecalc?: boolean;
  /** scroll this cell into view each time a new target object is passed */
  scrollTarget?: Selection | null;
  testId?: string;
}

function positionOf(rows: AxisEntry[], cols: AxisEntry[], at: Selection): GridPosition | null {
  const ri = indexOnAxis(rows, at.r, at.side);
  const ci = indexOnAxis(cols, at.c, at.side);
  return ri < 0 || ci < 0 ? null : { ri, ci };
}

/** The grid position a key press came from: the cell that has the focus. */
function positionFrom(target: EventTarget): GridPosition | null {
  const cell = target instanceof HTMLElement ? target.closest('td') : null;
  if (!cell?.dataset.ri || !cell.dataset.ci) return null;
  return { ri: Number(cell.dataset.ri), ci: Number(cell.dataset.ci) };
}

/** Whether a row lies wholly within the scrolled view, below the sticky column letters. */
function rowInView(container: HTMLElement, ri: number): boolean {
  const top = HEADER_PX + ri * ROW_PX - container.scrollTop;
  return container.clientHeight > 0 && top >= HEADER_PX && top + ROW_PX <= container.clientHeight;
}

function cellElement(container: HTMLElement, at: GridPosition): HTMLElement | null {
  return container.querySelector<HTMLElement>(`td[data-ri="${at.ri}"][data-ci="${at.ci}"]`);
}

export function Grid({
  rows,
  cols,
  selected,
  onSelect,
  onActivate,
  hideRecalc,
  scrollTarget,
  testId,
  before,
  after,
  changes,
  marks,
  edited,
  highlight,
  runRange,
}: GridProps): ReactElement {
  const structural = rows.some((e) => e.status !== 'same');
  const rowHeaderWidth = structural ? ROW_HEADER_WITH_TAG_PX : ROW_HEADER_PX;
  const ref = useRef<HTMLDivElement>(null);
  const widths = useMemo(
    () => cols.map((entry) => columnWidth(entry, before, after)),
    [cols, after, before],
  );
  const layers = useMemo<CellLayers>(
    () => ({ before, after, changes, marks, edited, highlight, runRange }),
    [before, after, changes, marks, edited, highlight, runRange],
  );
  // what the virtualiser returns only reaches DOM elements, never a memoised child
  // oxlint-disable-next-line react/incompatible-library
  const rowsInView = useVirtualizer({
    count: rows.length,
    getScrollElement: () => ref.current,
    estimateSize: () => ROW_PX,
    overscan: OVERSCAN_ROWS,
    paddingStart: HEADER_PX,
    getItemKey: (index) => axisKey(rows[index]),
  });
  const drawn = rowsInView.getVirtualItems();
  // the cell the Tab key reaches: the selection, else where the keyboard last was
  const [cursor, setCursor] = useState<GridPosition | null>(null);
  const tabStop = (selected ? positionOf(rows, cols, selected) : null) ?? cursor;
  const firstDrawn = drawn.length ? drawn[0].index : 0;
  const lastDrawn = drawn.length ? drawn[drawn.length - 1].index : -1;
  // a tab stop scrolled out of the drawn rows falls back to the first drawn cell
  const tabRow = tabStop && tabStop.ri >= firstDrawn && tabStop.ri <= lastDrawn ? tabStop : null;
  const firstCellCi = drawn.length ? cols.findIndex((col) => cellAt(rows[firstDrawn], col)) : -1;

  // cells to focus or scroll to once their rows are drawn
  const pendingFocus = useRef<GridPosition | null>(null);
  const pendingScroll = useRef<{ target: Selection; asked: boolean } | null>(null);
  useEffect(() => {
    if (scrollTarget) pendingScroll.current = { target: scrollTarget, asked: false };
  }, [scrollTarget]);
  // runs after every render: a row asked for may only now be drawn
  useEffect(() => {
    const container = ref.current;
    if (!container) return;
    const focus = pendingFocus.current;
    if (focus) {
      const el = cellElement(container, focus);
      if (el) {
        pendingFocus.current = null;
        el.focus({ preventScroll: true });
        revealCell(container, el);
      }
    }
    const scroll = pendingScroll.current;
    if (scroll) {
      const { side, r, c } = scroll.target;
      const el = container.querySelector<HTMLElement>(`td[data-k="${side}:${r}:${c}"]`);
      if (el) {
        pendingScroll.current = null;
        scrollWithin(container, el);
      } else if (!scroll.asked) {
        const at = positionOf(rows, cols, scroll.target);
        // a row already within the view is only waiting to be drawn (on the first render the
        // view has not been measured yet), so it is left where it is, as for a drawn row
        if (at && !rowInView(container, at.ri)) {
          scroll.asked = true;
          rowsInView.scrollToIndex(at.ri, { align: 'center' });
        }
      }
    }
  });

  const onKeyDown = (e: KeyboardEvent<HTMLTableElement>): void => {
    const from = positionFrom(e.target);
    if (!from) return;
    if (e.key === 'Enter') {
      const at = cellAt(rows[from.ri], cols[from.ci]);
      if (at && onActivate) {
        e.preventDefault();
        onActivate(at);
      }
      return;
    }
    if (!isMoveKey(e.key)) return;
    e.preventDefault();
    // a screenful of rows, less one so the row moved from stays in sight
    const page = Math.max(
      1,
      Math.floor(((ref.current?.clientHeight ?? 0) - HEADER_PX) / ROW_PX) - 1,
    );
    const to = nextPosition(e.key, e.ctrlKey || e.metaKey, from, rows, cols, page);
    if (!to) return;
    const at = cellAt(rows[to.ri], cols[to.ci]);
    if (!at) return;
    setCursor(to);
    pendingFocus.current = to;
    if (to.ri < firstDrawn || to.ri > lastDrawn) rowsInView.scrollToIndex(to.ri);
    onSelect?.(at, 'keyboard');
  };

  const spaceAbove = drawn.length ? drawn[0].start - HEADER_PX : 0;
  const spaceBelow = drawn.length ? rowsInView.getTotalSize() - drawn[drawn.length - 1].end : 0;
  return (
    <div className="grid-wrap" ref={ref} data-testid={testId}>
      <table
        className={`sheet ${hideRecalc ? 'hide-recalc' : ''} ${structural ? 'has-axis' : ''}`}
        style={{ width: rowHeaderWidth + widths.reduce((sum, w) => sum + w, 0) }}
        // a table is the usual base for an ARIA grid (WAI-ARIA Authoring Practices, data grid)
        // oxlint-disable-next-line jsx-a11y/no-noninteractive-element-to-interactive-role
        role="grid"
        aria-label={after?.name ?? before?.name}
        aria-rowcount={rows.length + 1}
        aria-colcount={cols.length + 1}
        onKeyDown={onKeyDown}
      >
        <colgroup>
          <col style={{ width: rowHeaderWidth }} />
          {cols.map((entry, i) => (
            <col key={axisKey(entry)} style={{ width: widths[i] }} />
          ))}
        </colgroup>
        <thead>
          <tr aria-rowindex={1}>
            <th className="corner rh" aria-hidden />
            {cols.map((entry, ci) => (
              <th
                key={axisKey(entry)}
                scope="col"
                aria-colindex={ci + 2}
                className={`${columnClass(entry.status)} ${isSelectedAxis(entry, selected, 'c') ? 'sel-col' : ''}`}
                title={COLUMN_TITLE[entry.status]}
                data-axis={entry.status !== 'same' ? entry.status : undefined}
              >
                {colLetters(axisNumber(entry))}
                {entry.status !== 'same' ? (
                  <span className="axis-tag">
                    {entry.status === 'inserted' ? '+ inserted' : '− deleted'}
                  </span>
                ) : null}
              </th>
            ))}
          </tr>
        </thead>
        <tbody>
          {spaceAbove > 0 ? <tr aria-hidden style={{ height: spaceAbove }} /> : null}
          {drawn.map((item, n) => {
            const ri = item.index;
            const rowEntry = rows[ri];
            const rowTint = rowClass(rowEntry.status);
            const rowSelected = isSelectedAxis(rowEntry, selected, 'r');
            return (
              <tr
                key={item.key}
                ref={rowsInView.measureElement}
                data-index={ri}
                aria-rowindex={ri + 2}
                className={`${rowTint} ${rowSelected ? 'sel-row' : ''}`}
              >
                <th
                  scope="row"
                  aria-colindex={1}
                  className="rh"
                  title={ROW_TITLE[rowEntry.status]}
                  data-axis={rowEntry.status !== 'same' ? rowEntry.status : undefined}
                >
                  {rowEntry.new ?? rowEntry.old}
                  {rowEntry.status !== 'same' ? (
                    <span className="axis-tag">
                      {rowEntry.status === 'inserted' ? 'inserted' : 'deleted'}
                    </span>
                  ) : null}
                </th>
                {cols.map((colEntry, ci) => {
                  const at = cellAt(rowEntry, colEntry);
                  const isSelected =
                    at !== null &&
                    selected?.side === at.side &&
                    selected.r === at.r &&
                    selected.c === at.c;
                  const tabbable = tabRow
                    ? tabRow.ri === ri && tabRow.ci === ci
                    : n === 0 && ci === firstCellCi;
                  return (
                    <GridCell
                      key={axisKey(colEntry)}
                      rowEntry={rowEntry}
                      colEntry={colEntry}
                      ri={ri}
                      ci={ci}
                      rowTint={rowTint}
                      layers={layers}
                      selected={isSelected}
                      tabbable={tabbable}
                      onSelect={onSelect}
                    />
                  );
                })}
              </tr>
            );
          })}
          {spaceBelow > 0 ? <tr aria-hidden style={{ height: spaceBelow }} /> : null}
        </tbody>
      </table>
    </div>
  );
}
