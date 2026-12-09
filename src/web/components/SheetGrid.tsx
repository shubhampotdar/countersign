/**
 * One worksheet drawn as a table, the way the diff, the version preview and
 * the editor show it: aligned rows and columns (inserted and deleted ones
 * marked), each changed cell tinted by kind, the selection outlined.
 */
import { useEffect, useMemo, useRef, type CSSProperties, type ReactElement } from 'react';
import type { AxisEntry, CellChange, CellModel, SheetModel } from '../../engine/browser';

const LETTERS_IN_ALPHABET = 26;
const CHAR_CODE_A = 65;

/** 1 → "A", 27 → "AA". */
export function colLetters(col: number): string {
  let letters = '';
  for (let n = col; n > 0; n = Math.floor((n - 1) / LETTERS_IN_ALPHABET)) {
    letters = String.fromCharCode(CHAR_CODE_A + ((n - 1) % LETTERS_IN_ALPHABET)) + letters;
  }
  return letters;
}

/** "A" → 1, "AA" → 27: the inverse of colLetters. */
export function columnNumber(letters: string): number {
  let col = 0;
  for (const letter of letters) {
    col = col * LETTERS_IN_ALPHABET + (letter.charCodeAt(0) - CHAR_CODE_A + 1);
  }
  return col;
}

/** A1-style address of a cell. */
export function a1(r: number, c: number): string {
  return `${colLetters(c)}${r}`;
}

/** The key a sheet model stores a cell under. */
export function cellKey(r: number, c: number): string {
  return `${r}:${c}`;
}

/** A cell on one side of the diff: new-sheet coordinates, or old ones for deleted rows and columns. */
export interface Selection {
  r: number;
  c: number;
  side: 'new' | 'old';
}

/** One row or column on both sides, as the grid shows it when nothing was inserted or deleted. */
export function plainAxis(count: number, extra = 0): AxisEntry[] {
  const axis: AxisEntry[] = [];
  for (let i = 1; i <= count + extra; i++) axis.push({ old: i, new: i, status: 'same' });
  return axis;
}

/** Every entry exists on at least one side; old and new numbers are each used once per axis. */
function axisKey(entry: AxisEntry): string {
  return `${entry.old ?? '-'}:${entry.new ?? '-'}`;
}

function axisNumber(entry: AxisEntry): number {
  return entry.new ?? entry.old ?? 0;
}

/** The tint of an inserted or deleted column header. */
function columnClass(status: AxisEntry['status']): string {
  if (status === 'inserted') return 'k-ins';
  if (status === 'deleted') return 'k-del';
  return '';
}

/** The tint of an inserted or deleted row. */
function rowClass(status: AxisEntry['status']): string {
  if (status === 'inserted') return 'r-ins';
  if (status === 'deleted') return 'r-del';
  return '';
}

const COLUMN_TITLE: Record<AxisEntry['status'], string | undefined> = {
  same: undefined,
  inserted: 'Column inserted',
  deleted: 'Column deleted',
};
const ROW_TITLE: Record<AxisEntry['status'], string | undefined> = {
  same: undefined,
  inserted: 'Row inserted',
  deleted: 'Row deleted (shown as it was)',
};

/** A run of cells to outline, in new-sheet coordinates. */
export interface CellRange {
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}

function inRange(range: CellRange | null | undefined, r: number, c: number): boolean {
  if (!range) return false;
  return r >= range.r1 && r <= range.r2 && c >= range.c1 && c <= range.c2;
}

/** Style-key parts: "b" bold, "i" italic, "cAARRGGBB" font colour, "fAARRGGBB" fill. */
const ARGB_PART_LENGTH = 9;
/** Plain black text is the default; writing it out would override the diff's own colours. */
const DEFAULT_FONT_PART = 'FF000000';

function isNumeric(cell: CellModel): boolean {
  const { value } = cell;
  return (
    typeof value === 'number' || (typeof value === 'object' && value !== null && 'date' in value)
  );
}

/** The cell's own formatting from its style key: class names for bold and italic, colours inline. */
function styleOf(cell: CellModel | undefined): { cls: string; style: CSSProperties } {
  const style: CSSProperties = {};
  let cls = '';
  if (!cell) return { cls, style };
  if (isNumeric(cell)) cls += ' num';
  for (const part of (cell.styleKey ?? '').split('|')) {
    const isArgb = part.length === ARGB_PART_LENGTH;
    if (part === 'b') cls += ' b';
    else if (part === 'i') cls += ' i';
    else if (part.startsWith('c') && isArgb && part.slice(1) !== DEFAULT_FONT_PART) {
      // drop the alpha byte: "cFF1F2A44" → "#1F2A44"
      style.color = `#${part.slice(3)}`;
    } else if (part.startsWith('f') && isArgb) style.background = `#${part.slice(3)}`;
  }
  return { cls, style };
}

/**
 * Bring el into view inside a scrolling container without scrolling the page.
 * An axis on which the element is already fully visible (outside the sticky
 * column headers and row numbers) is left alone; horizontally the view lands
 * on a clean column edge, so no column is left half under the row numbers.
 */
export function scrollWithin(container: HTMLElement, el: HTMLElement): void {
  const box = container.getBoundingClientRect();
  const target = el.getBoundingClientRect();
  const stickyLeft =
    container.querySelector<HTMLElement>('tbody th.rh')?.getBoundingClientRect().width ?? 0;
  const stickyTop =
    container.querySelector<HTMLElement>('thead')?.getBoundingClientRect().height ?? 0;
  const viewWidth = container.clientWidth;
  const viewHeight = container.clientHeight;
  let top = container.scrollTop;
  let left = container.scrollLeft;
  if (target.top < box.top + stickyTop || target.bottom > box.top + viewHeight) {
    top = container.scrollTop + (target.top - box.top) - viewHeight / 2 + target.height / 2;
  }
  if (target.left < box.left + stickyLeft || target.right > box.left + viewWidth) {
    const cellLeft = target.left - box.left + container.scrollLeft;
    const cellRight = cellLeft + target.width;
    // column edges, as scroll positions that put that column right after the row numbers
    const edges = [...container.querySelectorAll<HTMLElement>('thead th:not(.corner)')]
      .map((th) => th.offsetLeft - stickyLeft)
      .filter((edge) => edge >= 0);
    if (target.left < box.left + stickyLeft) left = cellLeft - stickyLeft;
    else left = edges.find((edge) => edge >= cellRight - viewWidth) ?? cellLeft - stickyLeft;
    left = Math.max(0, Math.min(left, cellLeft - stickyLeft));
  }
  if (top !== container.scrollTop || left !== container.scrollLeft) {
    container.scrollTo({ top: Math.max(0, top), left, behavior: 'smooth' });
  }
}

/**
 * A cell's own colours under the diff's highlights. A cell with its own fill
 * (a dark header, say) keeps fill and text colour inside a tinted inserted or
 * deleted row or column (the tint shows as an edge instead), and a highlighted
 * changed cell drops a text colour that was chosen for its own fill.
 */
function cellStyle(
  style: CSSProperties,
  changed: boolean,
  tinted: boolean,
): CSSProperties | undefined {
  if (changed) return style.background ? undefined : { color: style.color };
  if (tinted) return style.background ? style : { color: style.color };
  return style;
}

/** The highlight class of a cell: edited in the editor, changed (by kind), dimmed by a filter, or none. */
function changeClass(
  edited: string | undefined,
  change: CellChange | undefined,
  highlight: ((change: CellChange) => boolean) | undefined,
): string {
  if (edited !== undefined) return 'c-edited';
  if (!change) return '';
  if (highlight && !highlight(change)) return 'c-dim';
  if (change.hardcoded) return 'c-formula c-hard';
  return `c-${change.type}`;
}

function cellTitle(
  change: CellChange | undefined,
  cell: CellModel | undefined,
): string | undefined {
  if (change?.before) {
    const formula = change.before.formula ? `  (=${change.before.formula})` : '';
    return `Before: ${change.before.text}${formula}`;
  }
  return cell?.formula ? `=${cell.formula}` : undefined;
}

/** Whether the selected cell is in this row (axis 'r') or column (axis 'c'). */
function isSelectedAxis(
  entry: AxisEntry,
  selected: Selection | null | undefined,
  axis: 'r' | 'c',
): boolean {
  if (!selected) return false;
  const index = selected[axis];
  if (selected.side === 'new') return entry.new === index;
  return entry.old === index && entry.new === null;
}

interface GridProps {
  rows: AxisEntry[];
  cols: AxisEntry[];
  before?: SheetModel;
  after?: SheetModel;
  changes?: Map<string, CellChange>;
  selected?: Selection | null;
  onSelect?: (selection: Selection) => void;
  /** cells with a comment */
  marks?: Set<string>;
  /** text typed in the editor, by cell key */
  edited?: ReadonlyMap<string, string>;
  hideRecalc?: boolean;
  /** scroll this cell into view each time a new target object is passed */
  scrollTarget?: Selection | null;
  testId?: string;
  /** when a filter is on: whether a changed cell keeps its highlight */
  highlight?: (change: CellChange) => boolean;
  runRange?: CellRange | null;
}

/** Roughly the width of one character of Excel's default font, in CSS pixels. */
const PX_PER_CHAR = 7.2;
/** Excel's default column width, in characters. */
const DEFAULT_COL_CHARS = 10;
const COL_PADDING_PX = 8;
const MIN_COL_PX = 48;
const MAX_COL_PX = 360;
/** The row-number column; wider when rows were inserted or deleted, to fit the "inserted" tag. */
const ROW_HEADER_PX = 44;
const ROW_HEADER_WITH_TAG_PX = 104;

function columnWidth(entry: AxisEntry, before?: SheetModel, after?: SheetModel): number {
  const newWidth = entry.new ? after?.colWidths?.[entry.new] : undefined;
  const oldWidth = entry.old ? before?.colWidths?.[entry.old] : undefined;
  const chars = newWidth || oldWidth || DEFAULT_COL_CHARS;
  return Math.max(
    MIN_COL_PX,
    Math.min(MAX_COL_PX, Math.round(chars * PX_PER_CHAR + COL_PADDING_PX)),
  );
}

export function Grid({
  rows,
  cols,
  before,
  after,
  changes,
  selected,
  onSelect,
  marks,
  edited,
  hideRecalc,
  scrollTarget,
  testId,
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

  useEffect(() => {
    const container = ref.current;
    if (!scrollTarget || !container) return;
    const { side, r, c } = scrollTarget;
    const el = container.querySelector<HTMLElement>(`td[data-k="${side}:${r}:${c}"]`);
    if (el) scrollWithin(container, el);
  }, [scrollTarget]);

  return (
    <div className="grid-wrap" ref={ref} data-testid={testId}>
      <table
        className={`sheet ${hideRecalc ? 'hide-recalc' : ''} ${structural ? 'has-axis' : ''}`}
        style={{ width: rowHeaderWidth + widths.reduce((sum, w) => sum + w, 0) }}
      >
        <colgroup>
          <col style={{ width: rowHeaderWidth }} />
          {cols.map((entry, i) => (
            <col key={axisKey(entry)} style={{ width: widths[i] }} />
          ))}
        </colgroup>
        <thead>
          <tr>
            <th className="corner rh" aria-hidden />
            {cols.map((entry) => (
              <th
                key={axisKey(entry)}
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
          {rows.map((rowEntry) => {
            const rowTint = rowClass(rowEntry.status);
            const rowSelected = isSelectedAxis(rowEntry, selected, 'r');
            return (
              <tr key={axisKey(rowEntry)} className={`${rowTint} ${rowSelected ? 'sel-row' : ''}`}>
                <th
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
                {cols.map((colEntry) => (
                  <GridCell
                    key={axisKey(colEntry)}
                    rowEntry={rowEntry}
                    colEntry={colEntry}
                    rowTint={rowTint}
                    before={before}
                    after={after}
                    changes={changes}
                    selected={selected}
                    onSelect={onSelect}
                    marks={marks}
                    edited={edited}
                    highlight={highlight}
                    runRange={runRange}
                  />
                ))}
              </tr>
            );
          })}
        </tbody>
      </table>
    </div>
  );
}

function GridCell({
  rowEntry,
  colEntry,
  rowTint,
  before,
  after,
  changes,
  selected,
  onSelect,
  marks,
  edited,
  highlight,
  runRange,
}: Pick<
  GridProps,
  | 'before'
  | 'after'
  | 'changes'
  | 'selected'
  | 'onSelect'
  | 'marks'
  | 'edited'
  | 'highlight'
  | 'runRange'
> & {
  rowEntry: AxisEntry;
  colEntry: AxisEntry;
  /** the row's own tint class ('r-ins', 'r-del' or '') */
  rowTint: string;
}): ReactElement {
  // a cell in a deleted row or column only exists in the old sheet
  const useOld = rowEntry.new === null || colEntry.new === null;
  const side: Selection['side'] = useOld ? 'old' : 'new';
  const r = useOld ? rowEntry.old : rowEntry.new;
  const c = useOld ? colEntry.old : colEntry.new;
  if (r === null || c === null) return <td aria-hidden />;
  const sheet = useOld ? before : after;
  const key = cellKey(r, c);
  const cell = sheet?.cells[key];
  const { cls, style } = styleOf(cell);
  // a column tint only where the row itself is unchanged; inserted and deleted rows carry their own
  let columnTint = '';
  if (!useOld && rowEntry.status === 'same' && colEntry.status === 'inserted') columnTint = 'k-ins';
  if (useOld && rowEntry.status === 'same' && colEntry.status === 'deleted') columnTint = 'k-del';
  const change = useOld ? undefined : changes?.get(key);
  const editedText = useOld ? undefined : edited?.get(key);
  const highlightClass = changeClass(editedText, change, highlight);
  const tinted = Boolean(columnTint || rowTint);
  const ownFill = !highlightClass && tinted && style.background;
  const isSelected = selected?.side === side && selected.r === r && selected.c === c;
  const hasMark = !useOld && marks?.has(key);
  const classes = [
    cls,
    columnTint,
    highlightClass,
    isSelected ? 'sel' : '',
    !useOld && inRange(runRange, r, c) ? 'in-run' : '',
    ownFill ? 'own-fill' : '',
  ].join(' ');
  return (
    <td
      data-k={`${side}:${r}:${c}`}
      className={classes}
      style={cellStyle(style, Boolean(highlightClass), tinted)}
      title={cellTitle(change, cell)}
      onClick={() => onSelect?.({ r, c, side })}
    >
      {editedText ?? cell?.text ?? ''}
      {hasMark ? <span className="cmark" /> : null}
    </td>
  );
}
