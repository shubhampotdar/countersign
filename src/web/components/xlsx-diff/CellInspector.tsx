/**
 * The "Cell details" pane of a workbook diff: the selected cell before and
 * after, what kind of change it is, what moved it or what it feeds, and its
 * comment threads. With nothing selected it explains the colours.
 */
import { useEffect, useRef, useState, type ReactElement } from 'react';
import { MessageSquare } from 'lucide-react';
import type {
  AxisEntry,
  CellChange,
  CellModel,
  ChangeRun,
  DriverRef,
  SheetDiff,
  SheetModel,
} from '../../../engine/browser';
import type { CommentThread } from '../../../shared/api/change-requests';
import { TEXT_SHOWN } from '../../../shared/api/bounds';
import { CELL_TEXT_MOST, type CellText } from '../../../shared/api/versions';
import { toApiError } from '../../api/client';
import { T } from '../../../shared/glossary';
import { XLSX_KINDS } from '../../../shared/kinds';
import { capitalize, plural } from '../../format';
import { NewComment, ThreadCard } from '../Comments';
import { a1, cellKey, type Selection } from '../sheet-grid/addresses';
import { STALE_REASON } from '../sheet-grid/cell-look';
import type { CellTrace } from './trace';
import type { TileState } from './tile-queue';
import { TraceDetails } from './TraceDetails';
import { movedRowsOf } from './row-matching';

const TYPE_LABEL: Record<CellChange['type'], string> = {
  input: T.input,
  formula: T.formula,
  recalc: T.recalc,
  format: T.format,
};

function TypeBadge({ change }: { change: CellChange }): ReactElement {
  if (change.hardcoded) {
    return <span className="type-badge bad">Formula replaced by a typed value</span>;
  }
  return <span className={`type-badge ${change.type}`}>{TYPE_LABEL[change.type]}</span>;
}

function KindLegend(): ReactElement {
  return (
    <div className="inspector">
      <div className="muted small">
        Click any cell to see what it was before and after, its formula, and comments. Use the list
        on the left, or Previous / Next, to step through the changes.
      </div>
      <div className="col small" style={{ gap: 6 }} data-testid="kind-legend">
        {XLSX_KINDS.map((def) => (
          <div key={def.key}>
            <i className={`swatch ${def.tone}`} /> <b>{capitalize(def.many)}</b>: {def.help}
          </div>
        ))}
      </div>
    </div>
  );
}

/** The selected cell's row and column; on the old side, the deleted entry wins over a kept one. */
function axisEntries(
  sheet: SheetDiff,
  selected: Selection,
): { row: AxisEntry | undefined; col: AxisEntry | undefined } {
  if (selected.side === 'new') {
    return {
      row: sheet.rows.find((e) => e.new === selected.r),
      col: sheet.cols.find((e) => e.new === selected.c),
    };
  }
  return {
    row:
      sheet.rows.find((e) => e.old === selected.r && e.new === null) ??
      sheet.rows.find((e) => e.old === selected.r),
    col: sheet.cols.find((e) => e.old === selected.c),
  };
}

/** Whether the cell sits in an inserted or deleted row or column, and what to call that. */
function structuralState(
  row: AxisEntry | undefined,
  col: AxisEntry | undefined,
): { tone: 'ins' | 'del'; label: string } | null {
  if (row?.status === 'inserted')
    return { tone: 'ins', label: row.atEnd ? T.rowAdded : T.rowInserted };
  if (row?.status === 'deleted') return { tone: 'del', label: T.rowDeleted };
  if (col?.status === 'inserted')
    return { tone: 'ins', label: col.atEnd ? T.colAdded : T.colInserted };
  if (col?.status === 'deleted') return { tone: 'del', label: T.colDeleted };
  return null;
}

function StateBadge({
  change,
  structural,
  sheet,
  stale,
}: {
  change: CellChange | undefined;
  structural: { tone: string; label: string } | null;
  sheet: SheetDiff;
  /** a formula the app could not compute: its value is the one Excel stored */
  stale: boolean;
}): ReactElement {
  if (change) return <TypeBadge change={change} />;
  if (structural)
    return <span className={`type-badge ${structural.tone}`}>{structural.label}</span>;
  if (sheet.status === 'added') return <span className="type-badge ins">New sheet</span>;
  // unchanged here may only mean not recomputed: said as such, never as plainly unchanged
  if (stale) return <span className="type-badge stale">Not recalculated</span>;
  return <span className="type-badge none">Unchanged</span>;
}

/**
 * Where the cells of a comparison of stored versions come a tile at a time: whether the tile
 * holding a cell is in, and a way to ask again for those that failed. Absent when the whole
 * workbooks are at hand.
 */
export interface CellTiles {
  before: (r: number, c: number) => TileState;
  after: (r: number, c: number) => TileState;
  retry: () => void;
  /** each version's cells cut to TEXT_SHOWN, and a way to read one whole */
  whole?: { before: WholeCells; after: WholeCells };
}

export interface WholeCells {
  isCut: (r: number, c: number) => boolean;
  readWhole: (r: number, c: number) => Promise<CellText>;
}

/** A cut cell of the selection: which one, so a whole text read for another is never shown. */
interface CutCell {
  key: string;
  read: () => Promise<CellText>;
}

/** A text the server cut even when asked for all of it: longer than Excel keeps in a cell. */
const TOO_LONG_TO_SHOW = `It is longer than the ${CELL_TEXT_MOST.toLocaleString('en-US')} characters Excel keeps in a cell.`;

type ShownAll =
  | { key: string; state: 'reading' }
  | { key: string; state: 'read'; cell: CellModel | undefined }
  | { key: string; state: 'failed'; words: string };

/** The cut cell's whole text, once asked for; never more than one cell is read at a time. */
function useShownAll(cut: CutCell | undefined): {
  shown: ShownAll | null;
  showAll: () => void;
} {
  const [all, setAll] = useState<ShownAll | null>(null);
  const shown = cut && all?.key === cut.key ? all : null;
  const showAll = (): void => {
    // pressed again while reading: the read under way answers
    if (!cut || shown?.state === 'reading') return;
    const { key } = cut;
    setAll({ key, state: 'reading' });
    cut.read().then(
      (whole) =>
        setAll(
          whole.clipped
            ? { key, state: 'failed', words: TOO_LONG_TO_SHOW }
            : { key, state: 'read', cell: whole.cell ?? undefined },
        ),
      (e: unknown) => setAll({ key, state: 'failed', words: toApiError(e).message }),
    );
  };
  return { shown, showAll };
}

/** The cell, when its version's window cut it. */
function cutCell(
  whole: WholeCells | undefined,
  r: number,
  c: number,
  side: 'old' | 'new',
): CutCell | undefined {
  if (!whole?.isCut(r, c)) return undefined;
  return { key: `${side}:${cellKey(r, c)}`, read: () => whole.readWhole(r, c) };
}

function CellValue({
  title,
  side,
  cell,
  state = 'loaded',
  onRetry,
  cut,
}: {
  title: string;
  side: 'before' | 'after';
  cell: CellModel | undefined;
  /** set when the window cut this cell's text: said, with a way to read it whole */
  cut?: CutCell;
  /** a cell not in a loaded tile is not known to be empty: said as loading, or not loaded */
  state?: TileState;
  onRetry?: () => void;
}): ReactElement {
  const { shown, showAll } = useShownAll(cut);
  const whole = shown?.state === 'read' ? shown.cell : cell;
  // Show all goes once all is shown: the focus it had moves to the text, which is then read out
  const value = useRef<HTMLDivElement>(null);
  const pressed = useRef(false);
  const read = shown?.state === 'read';
  useEffect(() => {
    if (!read || !pressed.current) return;
    pressed.current = false;
    value.current?.focus();
  }, [read]);
  return (
    <div className={`valbox ${side}`} data-testid={`cell-${side}`}>
      <div className="tiny muted bold">{title}</div>
      {state === 'loading' && !cell ? (
        <div className="v muted">Loading…</div>
      ) : state === 'failed' && !cell ? (
        <div className="v muted">
          This cell could not be loaded.{' '}
          <button type="button" className="btn sm" onClick={onRetry}>
            Try again
          </button>
        </div>
      ) : (
        <>
          <div className="v" data-testid="cell-value" ref={value} tabIndex={-1}>
            {whole?.text || '(empty)'}
          </div>
          {whole?.formula ? <div className="f">={whole.formula}</div> : null}
          {cut && shown?.state !== 'read' ? (
            <div className="small muted" data-testid="cell-cut">
              Shown cut at {TEXT_SHOWN.toLocaleString('en-US')} characters.{' '}
              {shown?.state === 'failed' ? (
                <output>Could not show all: {shown.words} </output>
              ) : null}
              <button
                type="button"
                className="btn sm"
                onClick={() => {
                  // the button goes once all is shown; the text it showed takes its focus
                  pressed.current = true;
                  showAll();
                }}
                aria-disabled={shown?.state === 'reading' || undefined}
              >
                {shown?.state === 'reading' ? 'Showing all…' : 'Show all'}
              </button>
            </div>
          ) : null}
        </>
      )}
    </div>
  );
}

export function CellInspector({
  sheet,
  selected,
  beforeSheet,
  afterSheet,
  change,
  run,
  trace,
  onDriver,
  threads,
  crId,
  canComment,
  onThreadsChanged,
  tiles,
}: {
  sheet: SheetDiff;
  selected: Selection | null;
  beforeSheet: SheetModel | undefined;
  afterSheet: SheetModel | undefined;
  change: CellChange | undefined;
  /** the run of the current change-list entry, when the selected cell is in it */
  run: ChangeRun | null;
  trace: CellTrace | null;
  onDriver: (driver: DriverRef) => void;
  threads: CommentThread[];
  crId?: number;
  canComment?: boolean;
  onThreadsChanged?: () => void;
  tiles?: CellTiles;
}): ReactElement {
  if (!selected) return <KindLegend />;
  const onNewSide = selected.side === 'new';
  const addr = a1(selected.r, selected.c);
  const { row, col } = axisEntries(sheet, selected);
  // a row added where a record moved to: its earlier side is the row it moved from
  const movedFrom =
    onNewSide && row?.old === null
      ? movedRowsOf(sheet).find((move) => move.to === selected.r)?.from
      : undefined;
  const oldR = row?.old ?? movedFrom ?? null;
  const oldC = col?.old ?? null;
  const beforeCell = oldR && oldC ? beforeSheet?.cells[cellKey(oldR, oldC)] : undefined;
  // a windowed comparison's earlier tile on its way, or failed: its box says so, even for a
  // cell no change describes (whose earlier value only the tile holds)
  const beforeState = oldR && oldC ? tiles?.before(oldR, oldC) : undefined;
  const afterCell = onNewSide ? afterSheet?.cells[cellKey(selected.r, selected.c)] : undefined;
  const structural = movedFrom ? { tone: 'move', label: 'Row moved' } : structuralState(row, col);
  const inserted = structural?.tone === 'ins';
  const moved = onNewSide && oldR && oldC && (oldR !== selected.r || oldC !== selected.c);
  const anchor =
    onNewSide && sheet.newName
      ? { sheet: sheet.newName, r: selected.r, c: selected.c, addr }
      : null;
  const refresh = (): void => onThreadsChanged?.();
  return (
    <div className="inspector" data-testid="inspector">
      <div className="row">
        <div className="grow">
          <div className="bold" style={{ fontSize: 15 }}>
            {sheet.newName ?? sheet.oldName}!{addr}
          </div>
          {change?.label ? <div className="muted small">{change.label}</div> : null}
        </div>
        <StateBadge
          change={change}
          structural={structural}
          sheet={sheet}
          stale={afterCell?.stale === true}
        />
      </div>
      {afterCell?.stale ? (
        <div className="banner warn small" data-testid="stale-note">
          <span>{STALE_REASON}</span>
        </div>
      ) : null}
      {run ? (
        <div className="banner info small" data-testid="run-note">
          One of {plural(run.count, 'cell')} in {run.range} that changed the same way.
        </div>
      ) : null}
      {movedFrom ? (
        <div className="small muted" data-testid="cell-moved">
          Moved from row {movedFrom}.
        </div>
      ) : moved ? (
        <div className="small muted">
          Was {a1(oldR, oldC)} before rows or columns were inserted or deleted.
        </div>
      ) : null}
      {(beforeCell || change?.before || beforeState === 'loading' || beforeState === 'failed') &&
      !inserted ? (
        <CellValue
          title="BEFORE"
          side="before"
          cell={beforeCell}
          state={beforeState}
          onRetry={tiles?.retry}
          cut={oldR && oldC ? cutCell(tiles?.whole?.before, oldR, oldC, 'old') : undefined}
        />
      ) : null}
      {onNewSide ? (
        <CellValue
          title={inserted || sheet.status === 'added' ? 'NEW' : 'AFTER'}
          side="after"
          cell={afterCell}
          state={tiles?.after(selected.r, selected.c)}
          onRetry={tiles?.retry}
          cut={cutCell(tiles?.whole?.after, selected.r, selected.c, 'new')}
        />
      ) : null}
      {change?.type === 'recalc' ? (
        <div className="small muted">
          The formula is unchanged; the result moved because a cell it depends on changed.
        </div>
      ) : null}
      <TraceDetails trace={trace} onDriver={onDriver} />
      {change?.formatToo ? (
        <div className="small muted">The number format or style of this cell changed as well.</div>
      ) : null}
      {change?.type === 'format' ? (
        <div className="small muted">
          Only the look of this cell changed (number format, font or fill); its value and formula
          are the same.
        </div>
      ) : null}
      {change?.hardcoded ? (
        <div className="banner warn small">
          A formula was overwritten with a typed number. This breaks the link to the inputs.
        </div>
      ) : null}
      {crId !== undefined && anchor ? (
        <div className="col" style={{ gap: 10 }}>
          <div className="row small bold">
            <MessageSquare size={14} /> Comments on this cell
          </div>
          {threads.map((thread) => (
            <ThreadCard
              key={thread.id}
              t={thread}
              compact
              onChanged={refresh}
              canWrite={canComment}
            />
          ))}
          {canComment ? (
            <NewComment
              crId={crId}
              anchor={anchor}
              onChanged={refresh}
              placeholder={`Comment on ${addr}…`}
            />
          ) : null}
        </div>
      ) : null}
    </div>
  );
}
