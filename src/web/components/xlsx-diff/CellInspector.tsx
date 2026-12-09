/**
 * The "Cell details" pane of a workbook diff: the selected cell before and
 * after, what kind of change it is, what moved it or what it feeds, and its
 * comment threads. With nothing selected it explains the colours.
 */
import type { ReactElement } from 'react';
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
import { T } from '../../../shared/glossary';
import { XLSX_KINDS } from '../../../shared/kinds';
import { capitalize, plural } from '../../format';
import { NewComment, ThreadCard } from '../Comments';
import { DriverChip, driverKey } from '../Impact';
import { a1, cellKey, type Selection } from '../sheet-grid/addresses';
import type { CellTrace } from './trace';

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
  if (row?.status === 'inserted') return { tone: 'ins', label: 'Row inserted' };
  if (row?.status === 'deleted') return { tone: 'del', label: 'Row deleted' };
  if (col?.status === 'inserted') return { tone: 'ins', label: 'Column inserted' };
  if (col?.status === 'deleted') return { tone: 'del', label: 'Column deleted' };
  return null;
}

function StateBadge({
  change,
  structural,
  sheet,
}: {
  change: CellChange | undefined;
  structural: { tone: string; label: string } | null;
  sheet: SheetDiff;
}): ReactElement {
  if (change) return <TypeBadge change={change} />;
  if (structural)
    return <span className={`type-badge ${structural.tone}`}>{structural.label}</span>;
  if (sheet.status === 'added') return <span className="type-badge ins">New sheet</span>;
  return <span className="type-badge none">Unchanged</span>;
}

function CellValue({
  title,
  side,
  cell,
}: {
  title: string;
  side: 'before' | 'after';
  cell: CellModel | undefined;
}): ReactElement {
  return (
    <div className={`valbox ${side}`}>
      <div className="tiny muted bold">{title}</div>
      <div className="v">{cell?.text || '(empty)'}</div>
      {cell?.formula ? <div className="f">={cell.formula}</div> : null}
    </div>
  );
}

function TraceDetails({
  trace,
  onDriver,
}: {
  trace: CellTrace | null;
  onDriver: (driver: DriverRef) => void;
}): ReactElement {
  let movedBy: ReactElement | null = null;
  if (trace?.movedBy?.length) {
    movedBy = (
      <div className="trace-box" data-testid="cell-drivers">
        <div className="tiny muted bold">MOVED BY</div>
        {trace.movedBy.map((driver) => (
          <DriverChip key={driverKey(driver)} d={driver} onPick={onDriver} testId="cell-driver" />
        ))}
      </div>
    );
  } else if (trace?.movedBy) {
    movedBy = (
      <div className="small muted" data-testid="cell-drivers-none">
        No edit here feeds this cell through formulas the app can follow.
      </div>
    );
  }
  let feeds: ReactElement | null = null;
  if (trace?.feeds?.length) {
    feeds = (
      <div className="trace-box" data-testid="cell-feeds">
        <div className="tiny muted bold">FEEDS KEY OUTPUTS</div>
        <div className="small">{trace.feeds.join(' · ')}</div>
      </div>
    );
  } else if (trace?.feeds) {
    feeds = (
      <div className="small muted" data-testid="cell-feeds-none">
        Feeds none of the key outputs.
      </div>
    );
  }
  return (
    <>
      {movedBy}
      {feeds}
    </>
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
}): ReactElement {
  if (!selected) return <KindLegend />;
  const onNewSide = selected.side === 'new';
  const addr = a1(selected.r, selected.c);
  const { row, col } = axisEntries(sheet, selected);
  const oldR = row?.old ?? null;
  const oldC = col?.old ?? null;
  const beforeCell = oldR && oldC ? beforeSheet?.cells[cellKey(oldR, oldC)] : undefined;
  const afterCell = onNewSide ? afterSheet?.cells[cellKey(selected.r, selected.c)] : undefined;
  const structural = structuralState(row, col);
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
        <StateBadge change={change} structural={structural} sheet={sheet} />
      </div>
      {run ? (
        <div className="banner info small" data-testid="run-note">
          One of {plural(run.count, 'cell')} in {run.range} that changed the same way.
        </div>
      ) : null}
      {moved ? (
        <div className="small muted">
          Was {a1(oldR, oldC)} before rows or columns were inserted or deleted.
        </div>
      ) : null}
      {(beforeCell || change?.before) && !inserted ? (
        <CellValue title="BEFORE" side="before" cell={beforeCell} />
      ) : null}
      {onNewSide ? (
        <CellValue
          title={inserted || sheet.status === 'added' ? 'NEW' : 'AFTER'}
          side="after"
          cell={afterCell}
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
              onPosted={refresh}
              placeholder={`Comment on ${addr}…`}
            />
          ) : null}
        </div>
      ) : null}
    </div>
  );
}
