/**
 * The workbook diff: kind filter and Previous/Next on top, then three panes:
 * the change list, the sheet grid (with sheet tabs) and the cell details.
 * State and moves live in useChangeNavigation; the list, the details and the
 * pure list logic each have their own module next to this one.
 */
import { useMemo, useState, type ReactElement } from 'react';
import {
  ChevronLeft,
  ChevronRight,
  Eye,
  EyeOff,
  FileMinus2,
  FilePlus2,
  Minus,
  Pencil,
  Plus,
} from 'lucide-react';
import {
  editsOf,
  type CellChange,
  type SheetDiff,
  type WorkbookDiff,
  type WorkbookModel,
} from '../../../engine/browser';
import type { CommentThread, KeyOutputPlacement } from '../../../shared/api-types';
import type { KindKey } from '../../../shared/kinds';
import { plural } from '../../format';
import { KindFilter } from '../Kinds';
import { Grid, a1, cellKey, type CellRange, type Selection } from '../SheetGrid';
import { CellInspector } from './CellInspector';
import { ChangeGroup } from './ChangeList';
import { changeItems, navPosText, runKind, type Place } from './items';
import { traceCell } from './trace';
import { useChangeNavigation } from './useChangeNavigation';

interface Props {
  diff: WorkbookDiff;
  before: WorkbookModel;
  after: WorkbookModel;
  threads?: CommentThread[];
  crId?: number;
  canComment?: boolean;
  onThreadsChanged?: () => void;
  /** a cell to arrive at (from a link or a comment) */
  initialFocus?: Place | null;
  /** key outputs in both versions, so the cell details can say which outputs an edited cell feeds */
  outputs?: KeyOutputPlacement[] | null;
}

function inRange(range: CellRange, selection: Selection): boolean {
  return (
    selection.side === 'new' &&
    selection.r >= range.r1 &&
    selection.r <= range.r2 &&
    selection.c >= range.c1 &&
    selection.c <= range.c2
  );
}

export function XlsxDiffView({
  diff,
  before,
  after,
  threads = [],
  crId,
  canComment,
  onThreadsChanged,
  initialFocus,
  outputs,
}: Props): ReactElement {
  const sheets = diff.sheets;
  const items = useMemo(() => changeItems(diff), [diff]);
  const [active, setActive] = useState<ReadonlySet<KindKey>>(new Set());
  const [showRecalc, setShowRecalc] = useState(true);
  const [recalcOpen, setRecalcOpen] = useState<ReadonlySet<number>>(new Set());
  const nav = useChangeNavigation({ sheets, items, active, initialFocus });
  const { sheetIndex, selected, current } = nav;

  const sheet: SheetDiff | undefined = sheets[sheetIndex];
  const beforeSheet = sheet?.oldName
    ? before.sheets.find((s) => s.name === sheet.oldName)
    : undefined;
  const afterSheet = sheet?.newName
    ? after.sheets.find((s) => s.name === sheet.newName)
    : undefined;
  const changeMap = useMemo(
    () => new Map((sheet?.changes ?? []).map((c) => [cellKey(c.newR, c.newC), c])),
    [sheet],
  );
  const selectedChange =
    selected?.side === 'new' ? changeMap.get(cellKey(selected.r, selected.c)) : undefined;

  // comment threads on this sheet's cells, by cell
  const sheetThreads = useMemo(() => {
    const byCell = new Map<string, CommentThread[]>();
    for (const thread of threads) {
      const { anchor } = thread;
      if (thread.outdated || !anchor?.sheet || anchor.sheet !== sheet?.newName) continue;
      if (anchor.r === undefined || anchor.c === undefined) continue;
      const key = cellKey(anchor.r, anchor.c);
      byCell.set(key, [...(byCell.get(key) ?? []), thread]);
    }
    return byCell;
  }, [threads, sheet]);
  const marks = useMemo(() => new Set(sheetThreads.keys()), [sheetThreads]);
  const selectedThreads =
    selected?.side === 'new' ? (sheetThreads.get(cellKey(selected.r, selected.c)) ?? []) : [];

  const highlight = useMemo(
    () => (active.size === 0 ? undefined : (c: CellChange) => active.has(runKind(c))),
    [active],
  );
  // outline the current run when it spans more than one cell on the sheet shown
  const runRange =
    current?.type === 'run' && current.sheetIndex === sheetIndex && current.run.count > 1
      ? current.run
      : null;

  // where a recalculated cell's move came from, and which key outputs an edited cell feeds
  const edits = useMemo(() => editsOf(before, after, diff), [before, after, diff]);
  const trace = useMemo(() => {
    if (!selected || !sheet) return null;
    return traceCell({ selected, sheet, change: selectedChange, edits, before, after, outputs });
  }, [selected, sheet, selectedChange, edits, before, after, outputs]);

  if (!sheet) return <div className="empty">This workbook has no sheets.</div>;

  const toggleKind = (kind: KindKey): void => {
    const next = new Set(active);
    if (next.has(kind)) next.delete(kind);
    else next.add(kind);
    setActive(next);
    nav.clearCurrent();
  };
  const toggleRecalc = (index: number): void => {
    const next = new Set(recalcOpen);
    if (next.has(index)) next.delete(index);
    else next.add(index);
    setRecalcOpen(next);
  };

  return (
    <div className="col" style={{ gap: 10 }}>
      <div className="diff-toolbar">
        <KindFilter
          kind="xlsx"
          counts={diff.counts}
          active={active}
          onToggle={toggleKind}
          onAll={() => {
            setActive(new Set());
            nav.clearCurrent();
          }}
        />
        <span className="grow" />
        <div className="row nav-box" style={{ gap: 4 }}>
          <button
            type="button"
            className="btn sm"
            onClick={() => nav.step(-1)}
            disabled={!nav.steps.length}
            data-testid="nav-prev"
            title="Previous change (k)"
          >
            <ChevronLeft size={14} /> Previous
          </button>
          <span className="small muted nav-pos" data-testid="nav-pos">
            {navPosText(nav.position, nav.steps.length)}
          </span>
          <button
            type="button"
            className="btn sm"
            onClick={() => nav.step(1)}
            disabled={!nav.steps.length}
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
            onChange={(e) => setShowRecalc(e.target.checked)}
          />
          {showRecalc ? <Eye size={14} /> : <EyeOff size={14} />} Highlight recalculated
        </label>
      </div>
      <div className="diff-layout">
        <div className="pane">
          <div className="pane-h">
            Changes <span className="grow" />
            <span className="tiny muted">j / k to step</span>
          </div>
          <div className="pane-b" data-testid="change-list">
            {sheets.map((s, index) => (
              <ChangeGroup
                key={sheetKey(s)}
                sheet={s}
                items={items.filter((item) => item.sheetIndex === index)}
                active={active}
                current={current}
                recalcOpen={recalcOpen.has(index)}
                onToggleRecalc={() => toggleRecalc(index)}
                onOpen={nav.open}
              />
            ))}
            {!nav.steps.length && active.size > 0 ? (
              <div className="empty small">No changes of this kind.</div>
            ) : null}
          </div>
        </div>
        <div className="pane">
          <div className="pane-h">
            <span className="ellipsis">{sheet.newName ?? sheet.oldName}</span>
            <SheetStatusTag sheet={sheet} />
            <span className="grow" />
            {runRange ? (
              <span className="tag run-tag" data-testid="run-range">
                {runRange.range} · {plural(runRange.count, 'cell')}
              </span>
            ) : null}
            {selected ? (
              <span className="mono muted">
                {selected.side === 'old' ? 'was ' : ''}
                {a1(selected.r, selected.c)}
              </span>
            ) : null}
          </div>
          <SheetBanner sheet={sheet} />
          <Grid
            // a fresh grid per sheet, so scrolling starts at the top-left
            key={sheetIndex}
            rows={sheet.rows}
            cols={sheet.cols}
            before={beforeSheet}
            after={afterSheet}
            changes={changeMap}
            selected={selected}
            onSelect={nav.selectCell}
            marks={marks}
            hideRecalc={!showRecalc}
            scrollTarget={nav.scrollTarget}
            testId="diff-grid"
            highlight={highlight}
            runRange={runRange}
          />
          <SheetTabs sheets={sheets} shown={sheetIndex} onShow={nav.showSheet} />
        </div>
        <div className="pane">
          <div className="pane-h">Cell details</div>
          <div className="pane-b">
            <CellInspector
              sheet={sheet}
              selected={selected}
              beforeSheet={beforeSheet}
              afterSheet={afterSheet}
              change={selectedChange}
              run={runRange && selected && inRange(runRange, selected) ? runRange : null}
              trace={trace}
              onDriver={nav.openDriver}
              threads={selectedThreads}
              crId={crId}
              canComment={canComment}
              onThreadsChanged={onThreadsChanged}
            />
          </div>
        </div>
      </div>
    </div>
  );
}

/** A sheet is named by its new name, or its old one if it was removed. */
function sheetName(sheet: SheetDiff): string | undefined {
  return sheet.newName ?? sheet.oldName;
}

/** Old names are unique among the old sheets and new names among the new, so the pair names a sheet. */
function sheetKey(sheet: SheetDiff): string {
  return `${sheet.oldName ?? ''}>${sheet.newName ?? ''}`;
}

function SheetStatusTag({ sheet }: { sheet: SheetDiff }): ReactElement | null {
  if (sheet.status === 'renamed') {
    return <span className="tag sheet">renamed from “{sheet.oldName}”</span>;
  }
  if (sheet.status === 'added') return <span className="tag ok">new sheet</span>;
  if (sheet.status === 'removed') return <span className="tag bad">sheet removed</span>;
  return null;
}

function SheetBanner({ sheet }: { sheet: SheetDiff }): ReactElement | null {
  if (sheet.status === 'added') {
    return (
      <div className="sheet-banner ins" data-testid="sheet-banner">
        <FilePlus2 size={14} /> This sheet is new in this version: every cell on it is new.
      </div>
    );
  }
  if (sheet.status === 'removed') {
    return (
      <div className="sheet-banner del" data-testid="sheet-banner">
        <FileMinus2 size={14} /> This sheet was removed. Shown as it was before.
      </div>
    );
  }
  if (sheet.status === 'renamed') {
    return (
      <div className="sheet-banner sheet" data-testid="sheet-banner">
        <Pencil size={13} /> Renamed from “{sheet.oldName}” to “{sheet.newName}”. Formulas pointing
        at it were renamed too; those are not counted as changes.
      </div>
    );
  }
  return null;
}

/** Changes a reader would look for on a sheet; recalculated cells are counted separately. */
function editCount(sheet: SheetDiff): number {
  const { counts } = sheet;
  return (
    counts.input +
    counts.formula +
    counts.format +
    counts.rowsInserted +
    counts.rowsDeleted +
    counts.colsInserted +
    counts.colsDeleted
  );
}

function SheetStatusIcon({ status }: { status: SheetDiff['status'] }): ReactElement | null {
  if (status === 'added') return <Plus size={12} color="#1b6b33" />;
  if (status === 'removed') return <Minus size={12} color="#8a241c" />;
  if (status === 'renamed') return <Pencil size={11} color="#1d5fa8" />;
  return null;
}

function ChangeCountDot({ sheet }: { sheet: SheetDiff }): ReactElement | null {
  const edits = editCount(sheet);
  if (edits > 0) return <span className="dot">{edits}</span>;
  if (sheet.counts.recalc > 0) {
    return (
      <span className="dot quiet" title="Recalculated only">
        {sheet.counts.recalc}
      </span>
    );
  }
  return null;
}

function SheetTabs({
  sheets,
  shown,
  onShow,
}: {
  sheets: SheetDiff[];
  shown: number;
  onShow: (index: number) => void;
}): ReactElement {
  return (
    <div className="sheet-tabs">
      {sheets.map((sheet, index) => (
        <button
          type="button"
          key={sheetKey(sheet)}
          className={`sheet-tab ${index === shown ? 'active' : ''} st-${sheet.status}`}
          onClick={() => onShow(index)}
          data-testid={`sheet-tab-${sheetName(sheet)}`}
        >
          <SheetStatusIcon status={sheet.status} />
          <span style={sheet.status === 'removed' ? { textDecoration: 'line-through' } : undefined}>
            {sheetName(sheet)}
          </span>
          <ChangeCountDot sheet={sheet} />
        </button>
      ))}
    </div>
  );
}
