/**
 * One worksheet drawn as a table, the way the diff, the version preview and
 * the editor show it: aligned rows and columns (inserted and deleted ones
 * marked), each changed cell tinted by kind, the selection outlined.
 *
 * Only the rows in view (and a few either side) are drawn, so a sheet of
 * thousands of rows opens as fast as a short one; on a wide sheet, only the
 * columns in view too. The table is an ARIA grid:
 * one cell is in the Tab order, and the arrow keys, Home, End, Page Up and
 * Page Down move between cells and select them. Shift with a move or a click widens the
 * selection to a range, and Ctrl or Cmd+C copies it as tab-separated rows (range.ts): on a
 * wide sheet the browser's own copy reaches only the columns drawn.
 */
import {
  useCallback,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  type ClipboardEvent,
  type FocusEvent,
  type KeyboardEvent,
  type ReactElement,
} from 'react';
import { useVirtualizer } from '@tanstack/react-virtual';
import type { AxisEntry } from '../../../engine/browser';
import { colLetters, type Selection } from './addresses';
import {
  ROW_HEADER_PX,
  ROW_HEADER_WITH_TAG_PX,
  axisKey,
  axisTag,
  axisTitle,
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
import { firstCellFrom, onSheet, toDraw, withSpaces, type DrawnPart } from './tab-stop';
import { heldModifier } from '../../keyboard';
import { plural, shownCount } from '../../format';
import {
  COPY_CELLS_MOST,
  inGridRange,
  rangeCells,
  rangeOf,
  rangeSize,
  rangeClip,
  type Clip,
  type GridRange,
} from './range';

export { COPY_CELLS_MOST };

/**
 * The text of cells to copy, row by row (null where no cell is), for a grid whose cells are not
 * all at hand: a promise while some are fetched, refused with why when they cannot be had.
 */
export type CopyCells = (cells: (Selection | null)[][]) => Clip | Promise<Clip>;

/** Puts a copy on the clipboard after its copy event is over: as a table too, where it has one and the browser can. */
function writeClip(clip: Clip): Promise<void> {
  if (clip.html === null || typeof ClipboardItem === 'undefined' || !navigator.clipboard.write)
    return navigator.clipboard.writeText(clip.text);
  return navigator.clipboard.write([
    new ClipboardItem({
      'text/plain': new Blob([clip.text], { type: 'text/plain' }),
      'text/html': new Blob([clip.html], { type: 'text/html' }),
    }),
  ]);
}

const sameCell = (a: Selection | null | undefined, b: Selection): boolean =>
  a?.side === b.side && a.r === b.r && a.c === b.c;

/** A row's height in CSS pixels: 24 plus its bottom border, fixed by sheet-grid.css. */
const ROW_PX = 25;
/** The column-letter header row above the first row. */
const HEADER_PX = 25;
/** Rows drawn beyond each edge of the view, so a quick scroll does not show blank rows. */
const OVERSCAN_ROWS = 12;
/** What a row matched uncertainly says when pointed at. */
const UNCERTAIN_ROW =
  'This row could also be matched with a different row of the earlier version: check its changes';
/** Columns drawn beyond each edge of the view. */
const OVERSCAN_COLS = 4;
/**
 * Wider than this, only the columns in view are drawn. A narrower sheet draws every column: it
 * costs little, and each row then holds all its cells, as a screen reader and find-in-page expect.
 */
export const WINDOW_COLUMNS_FROM = 40;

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
  /** bring `scrollTarget` into the page's view too, not only the grid's (a cell found by Find) */
  scrollPage?: boolean;
  /**
   * told which rows and columns are in view (as indexes into `rows` and `cols`, first and last)
   * each time they change, for a page that loads only those cells
   */
  onView?: (view: GridView) => void;
  /** the earlier version's rows another matching would read as a different record (R3) */
  uncertainRows?: ReadonlySet<number>;
  /** the text of a range copied; without it, read from the cells at hand */
  copyCells?: CopyCells;
  /**
   * Ctrl or Cmd+F on the grid: a find of the whole sheet, which on a wide one the browser's own
   * find cannot do (it sees only the columns drawn). Without it the browser's find is left be
   */
  onFind?: () => void;
  testId?: string;
}

/** The rows and columns in view, as indexes into the grid's `rows` and `cols`. */
export interface GridView {
  rows: [number, number];
  cols: [number, number];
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

/** Every column drawn: a sheet narrow enough not to window them. */
function allColumns(cols: AxisEntry[]): DrawnPart[] {
  return cols.map((entry, index) => ({ kind: 'drawn', index, key: axisKey(entry) }));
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
  scrollPage = false,
  onView,
  uncertainRows,
  copyCells,
  onFind,
  testId,
  before,
  after,
  changes,
  marks,
  decisionMarks,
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
    () => ({ before, after, changes, marks, decisionMarks, edited, highlight, runRange }),
    [before, after, changes, marks, decisionMarks, edited, highlight, runRange],
  );
  // where the keyboard last was; kept within this sheet, since a narrower one may follow
  const [lastFocus, setCursor] = useState<GridPosition | null>(null);
  const cursor = onSheet(lastFocus, rows, cols);
  // the cell the Tab key reaches: the selection, else where the keyboard last was
  const chosen = (selected ? positionOf(rows, cols, selected) : null) ?? cursor;
  // a range: from where Shift widened it to the cell it selected, while that cell stays selected
  const [extent, setExtent] = useState<{ anchor: GridPosition; upTo: Selection } | null>(null);
  const chosenRange: GridRange | null =
    extent && chosen && sameCell(selected, extent.upTo) ? rangeOf(extent.anchor, chosen) : null;
  const extendTo = (at: Selection, from: GridPosition | null): void => {
    const anchor = chosenRange && extent ? extent.anchor : from;
    if (anchor) setExtent({ anchor, upTo: at });
  };
  const latestExtend = useRef(extendTo);
  useLayoutEffect(() => {
    latestExtend.current = extendTo;
  });
  const latestChosen = useRef(chosen);
  useLayoutEffect(() => {
    latestChosen.current = chosen;
  });
  // a click with Shift widens the selection: noted as the click starts, before the cell's own
  const shiftClick = useRef(false);
  const [copyNote, setCopyNote] = useState('');
  // what the virtualiser returns only reaches DOM elements, never a memoised child
  // oxlint-disable-next-line react/incompatible-library
  const rowsInView = useVirtualizer({
    count: rows.length,
    getScrollElement: () => ref.current,
    estimateSize: () => ROW_PX,
    overscan: OVERSCAN_ROWS,
    paddingStart: HEADER_PX,
    getItemKey: (index) => axisKey(rows[index]),
    // the Tab stop and the focused cell stay drawn however far the view scrolls from them,
    // so the focus is never lost to the page
    rangeExtractor: (range) => toDraw(range, [chosen?.ri, cursor?.ri]),
  });
  const windowed = cols.length > WINDOW_COLUMNS_FROM;
  // oxlint-disable-next-line react/incompatible-library
  const colsInView = useVirtualizer({
    horizontal: true,
    enabled: windowed,
    count: cols.length,
    getScrollElement: () => ref.current,
    estimateSize: (index) => widths[index],
    overscan: OVERSCAN_COLS,
    paddingStart: rowHeaderWidth,
    getItemKey: (index) => axisKey(cols[index]),
    rangeExtractor: (range) => toDraw(range, [chosen?.ci, cursor?.ci]),
  });
  const colParts = windowed
    ? withSpaces(colsInView.getVirtualItems(), rowHeaderWidth, colsInView.getTotalSize())
    : allColumns(cols);
  // what is in view, without the rows and columns kept drawn for the keyboard far from it
  const rowRange = rowsInView.range;
  const colRange = windowed ? colsInView.range : { startIndex: 0, endIndex: cols.length - 1 };
  const viewRow1 = rowRange?.startIndex ?? -1;
  const viewRow2 = rowRange?.endIndex ?? -1;
  const viewCol1 = colRange?.startIndex ?? -1;
  const viewCol2 = colRange?.endIndex ?? -1;
  const latestView = useRef(onView);
  useLayoutEffect(() => {
    latestView.current = onView;
  });
  useEffect(() => {
    if (viewRow1 < 0 || viewCol1 < 0) return;
    latestView.current?.({ rows: [viewRow1, viewRow2], cols: [viewCol1, viewCol2] });
  }, [viewRow1, viewRow2, viewCol1, viewCol2]);
  const colDrawn = (ci: number): boolean =>
    colParts.some((part) => part.kind === 'drawn' && part.index === ci);
  const drawn = rowsInView.getVirtualItems();
  // with nothing chosen yet, Tab lands on the first row in view
  const firstInView = Math.ceil((rowsInView.scrollOffset ?? 0) / ROW_PX);
  const tabStop = chosen ?? firstCellFrom(firstInView, rows, cols);
  const firstDrawn = drawn.length ? drawn[0].index : 0;
  const lastDrawn = drawn.length ? drawn[drawn.length - 1].index : -1;

  // the cells get one function for the life of the grid, so a caller passing a new one on every
  // render (as an inline handler does) does not redraw every cell; it calls the latest
  const latestSelect = useRef(onSelect);
  useLayoutEffect(() => {
    latestSelect.current = onSelect;
  });
  const selectCell = useCallback((selection: Selection, by: SelectedBy) => {
    if (by === 'pointer' && shiftClick.current) {
      latestExtend.current(selection, latestChosen.current);
    }
    latestSelect.current?.(selection, by);
  }, []);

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
        scrollWithin(container, el, { page: scrollPage });
      } else if (!scroll.asked) {
        const at = positionOf(rows, cols, scroll.target);
        // a row already within the view is only waiting to be drawn (on the first render the
        // view has not been measured yet), so it is left where it is, as for a drawn row; a
        // column not drawn on a wide sheet is out of view, whatever the row
        const rowAway = at !== null && !rowInView(container, at.ri);
        const colAway = at !== null && windowed && !colDrawn(at.ci);
        if (at && (rowAway || colAway)) {
          scroll.asked = true;
          if (rowAway) rowsInView.scrollToIndex(at.ri, { align: 'center' });
          if (colAway) colsInView.scrollToIndex(at.ci, { align: 'center' });
        }
      }
    }
  });

  const onKeyDown = (e: KeyboardEvent<HTMLTableElement>): void => {
    const from = positionFrom(e.target);
    // Alt with an arrow is the browser's back and forward; Ctrl or Cmd only widens Home and End
    if (!from || e.altKey) return;
    if (onFind && e.key.toLowerCase() === 'f' && (e.ctrlKey || e.metaKey) && !e.shiftKey) {
      e.preventDefault();
      onFind();
      return;
    }
    if (e.key === 'Enter') {
      if (heldModifier(e)) return;
      const at = cellAt(rows[from.ri], cols[from.ci]);
      if (at && onActivate) {
        e.preventDefault();
        onActivate(at);
      }
      return;
    }
    if (!isMoveKey(e.key)) return;
    if ((e.ctrlKey || e.metaKey) && e.key !== 'Home' && e.key !== 'End') return;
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
    if (e.shiftKey) extendTo(at, from);
    setCursor(to);
    pendingFocus.current = to;
    if (to.ri < firstDrawn || to.ri > lastDrawn) rowsInView.scrollToIndex(to.ri);
    if (windowed && !colDrawn(to.ci)) colsInView.scrollToIndex(to.ci);
    onSelect?.(at, 'keyboard');
  };

  const onCopy = (e: ClipboardEvent<HTMLTableElement>): void => {
    // text chosen with the mouse is the browser's to copy
    if (window.getSelection()?.toString()) return;
    const area = chosenRange ?? (chosen ? rangeOf(chosen, chosen) : null);
    if (!area) return;
    e.preventDefault();
    const size = rangeSize(area);
    if (size > COPY_CELLS_MOST) {
      setCopyNote(
        `Too large to copy at once: ${shownCount(size)} cells, at most ${shownCount(COPY_CELLS_MOST)}. Choose a smaller range.`,
      );
      return;
    }
    const cells = rangeCells(rows, cols, area);
    // without the table a spreadsheet reads the text as typed, and can take "00123" for a number
    const copied = (clip: Clip): string =>
      clip.html === null
        ? `Copied ${plural(size, 'cell')} as plain text, because a cell holds a tab: numbers are written as stored, not as shown, and Excel may change values such as 00123.`
        : `Copied ${plural(size, 'cell')}.`;
    const clip = copyCells ? copyCells(cells) : rangeClip(cells, layers);
    if (!(clip instanceof Promise)) {
      e.clipboardData.setData('text/plain', clip.text);
      if (clip.html !== null) e.clipboardData.setData('text/html', clip.html);
      setCopyNote(copied(clip));
      return;
    }
    // the copy event is over by the time they come: written to the clipboard then
    setCopyNote('Getting the cells to copy…');
    clip
      .then((had) => writeClip(had).then(() => had))
      .then(
        (had) => setCopyNote(copied(had)),
        (error: unknown) =>
          setCopyNote(
            `Nothing was copied: ${error instanceof Error ? error.message : String(error)}`,
          ),
      );
  };

  // a cell focused by a click or by Tab is where the keyboard is
  const onFocus = (e: FocusEvent<HTMLTableElement>): void => {
    const at = positionFrom(e.target);
    if (at && (at.ri !== cursor?.ri || at.ci !== cursor.ci)) setCursor(at);
  };

  const parts = withSpaces(drawn, HEADER_PX, rowsInView.getTotalSize());
  return (
    <>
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
          aria-multiselectable={chosenRange ? true : undefined}
          onKeyDown={onKeyDown}
          onFocus={onFocus}
          onCopy={onCopy}
          onClickCapture={(e) => {
            shiftClick.current = e.shiftKey;
          }}
        >
          <colgroup>
            <col style={{ width: rowHeaderWidth }} />
            {colParts.map((part) => (
              <col
                key={part.key}
                style={{ width: part.kind === 'drawn' ? widths[part.index] : part.size }}
              />
            ))}
          </colgroup>
          <thead>
            <tr aria-rowindex={1}>
              <th className="corner rh" aria-hidden />
              {colParts.map((part) => {
                if (part.kind === 'space') return <th key={part.key} className="gap" aria-hidden />;
                const ci = part.index;
                const entry = cols[ci];
                return (
                  <th
                    key={part.key}
                    scope="col"
                    aria-colindex={ci + 2}
                    className={`${columnClass(entry.status)} ${isSelectedAxis(entry, selected, 'c') ? 'sel-col' : ''}`}
                    title={axisTitle(entry, 'c')}
                    data-axis={entry.status !== 'same' ? entry.status : undefined}
                  >
                    {colLetters(axisNumber(entry))}
                    {entry.status !== 'same' ? (
                      <span className="axis-tag">
                        {entry.status === 'inserted' ? '+ ' : '− '}
                        {axisTag(entry)}
                      </span>
                    ) : null}
                  </th>
                );
              })}
            </tr>
          </thead>
          <tbody>
            {parts.map((part) => {
              if (part.kind === 'space') {
                return <tr key={part.key} aria-hidden style={{ height: part.size }} />;
              }
              const ri = part.index;
              const rowEntry = rows[ri];
              const rowTint = rowClass(rowEntry.status);
              const rowSelected = isSelectedAxis(rowEntry, selected, 'r');
              const uncertain =
                rowEntry.old !== null && (uncertainRows?.has(rowEntry.old) ?? false);
              return (
                <tr
                  key={part.key}
                  aria-rowindex={ri + 2}
                  className={`${rowTint} ${rowSelected ? 'sel-row' : ''}`}
                >
                  <th
                    scope="row"
                    aria-colindex={1}
                    className={`rh ${uncertain ? 'uncertain' : ''}`}
                    title={uncertain ? UNCERTAIN_ROW : axisTitle(rowEntry, 'r')}
                    data-axis={rowEntry.status !== 'same' ? rowEntry.status : undefined}
                  >
                    {rowEntry.new ?? rowEntry.old}
                    {uncertain ? (
                      <>
                        <span className="axis-uncertain" aria-hidden>
                          ?
                        </span>
                        <span className="sr-only"> (could be matched another way)</span>
                      </>
                    ) : null}
                    {rowEntry.status !== 'same' ? (
                      <span className="axis-tag">{axisTag(rowEntry)}</span>
                    ) : null}
                  </th>
                  {colParts.map((colPart) => {
                    if (colPart.kind === 'space') {
                      return <td key={colPart.key} className="gap" aria-hidden />;
                    }
                    const ci = colPart.index;
                    const colEntry = cols[ci];
                    const at = cellAt(rowEntry, colEntry);
                    const isSelected =
                      at !== null &&
                      selected?.side === at.side &&
                      selected.r === at.r &&
                      selected.c === at.c;
                    const tabbable = tabStop?.ri === ri && tabStop.ci === ci;
                    return (
                      <GridCell
                        key={colPart.key}
                        rowEntry={rowEntry}
                        colEntry={colEntry}
                        ri={ri}
                        ci={ci}
                        rowTint={rowTint}
                        layers={layers}
                        selected={isSelected}
                        inSelection={!isSelected && inGridRange(chosenRange, ri, ci)}
                        tabbable={tabbable}
                        onSelect={onSelect ? selectCell : undefined}
                      />
                    );
                  })}
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
      {/* what a copy did, said as it happens */}
      <output className="copy-note small muted" data-testid="copy-note">
        {copyNote}
      </output>
    </>
  );
}
