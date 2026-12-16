/**
 * The workbook diff: kind filter and Previous/Next on top, then three panes:
 * the change list, the sheet grid (with sheet tabs) and the cell details.
 * State and moves live in useChangeNavigation; the list, the details and the
 * pure list logic each have their own module next to this one.
 */
import { useMemo, useState, type ReactElement } from 'react';
import { editsOf, type CellChange, type WorkbookModel } from '../../../engine/browser';
import type { SheetDiff, WorkbookDiff } from '../../../shared/api/engine';
import type { CommentThread, KeyOutputPlacement } from '../../../shared/api/change-requests';
import type { KindKey } from '../../../shared/kinds';
import { plural } from '../../format';
import { a1, cellKey, parseA1, type CellRange, type Selection } from '../sheet-grid/addresses';
import { AlsoDifferent, listsMore } from '../item-changes/AlsoDifferent';
import { ItemSections } from '../item-changes/ItemSections';
import { NotRecalculated } from './NotRecalculated';
import { workbookItemSections, type ItemChange } from '../item-changes/item-kinds';
import { Grid } from '../sheet-grid/Grid';
import type { DecisionMark } from '../sheet-grid/GridCell';
import { CellInspector } from './CellInspector';
import { ChangeGroup } from './ChangeList';
import { Notices } from '../Notices';
import { OtherChanges } from '../other-changes/OtherChanges';
import { KNOWN_DIFF_PARTS, otherChanges } from '../other-changes/other-changes';
import { DiffToolbar } from './DiffToolbar';
import { changeItems, runKind, type Place } from './items';
import { SheetBanner, SheetStatusTag, SheetTabs, sheetKey } from './SheetChrome';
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
  /** cells (by cell key, on the sheet shown) of a conflict, decided or not: the merged file's preview */
  decisionMarks?: ReadonlyMap<string, DecisionMark>;
  /**
   * whether the cell details trace what moved a cell and what it feeds; not where the models hold
   * one sheet of the workbook (the merged file's preview), where a trace would stop at its edge
   */
  traced?: boolean;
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
  decisionMarks,
  traced = true,
}: Props): ReactElement {
  const sheets = diff.sheets;
  const items = useMemo(() => changeItems(diff), [diff]);
  const others = useMemo(() => otherChanges(diff, KNOWN_DIFF_PARTS.xlsx), [diff]);
  const itemSections = useMemo(() => workbookItemSections(diff), [diff]);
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
    if (!traced || !selected || !sheet) return null;
    return traceCell({ selected, sheet, change: selectedChange, edits, before, after, outputs });
  }, [traced, selected, sheet, selectedChange, edits, before, after, outputs]);

  if (!sheet) {
    return (
      <div className="col" style={{ gap: 10 }}>
        <Notices notices={diff.notices} />
        <div className="empty">This workbook has no sheets.</div>
        <NotRecalculated cells={diff.notRecalculated} />
        <ItemSections sections={itemSections} />
        <AlsoDifferent items={diff.alsoDifferent} />
      </div>
    );
  }

  const showItem = (item: ItemChange): void => {
    const cell = 'address' in item && item.sheet ? parseA1(item.address ?? '') : null;
    if (cell && 'sheet' in item && item.sheet) nav.goTo({ sheet: item.sheet, ...cell });
  };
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
      <Notices notices={diff.notices} />
      <DiffToolbar
        counts={diff.counts}
        active={active}
        onToggleKind={toggleKind}
        onAllKinds={() => {
          setActive(new Set());
          nav.clearCurrent();
        }}
        position={nav.position}
        stepCount={nav.steps.length}
        listsMore={listsMore(itemSections, others, diff.alsoDifferent)}
        onStep={nav.step}
        showRecalc={showRecalc}
        onShowRecalc={setShowRecalc}
      />
      <OtherChanges changes={others} />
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
            decisionMarks={decisionMarks}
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
      <NotRecalculated cells={diff.notRecalculated} onShow={nav.goTo} />
      <ItemSections sections={itemSections} onPlace={showItem} />
      <AlsoDifferent items={diff.alsoDifferent} />
    </div>
  );
}
