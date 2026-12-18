/**
 * The workbook diff: kind filter and Previous/Next on top, then three panes:
 * the change list, the sheet grid (with sheet tabs) and the cell details.
 * State and moves live in useChangeNavigation; the list, the details and the
 * pure list logic each have their own module next to this one.
 *
 * A comparison of two stored versions draws its sheet from windows the server
 * sends as the view moves, and follows formulas on the server (R5); one of
 * uploads, or the merged file's preview, has the whole workbooks instead.
 */
import { useMemo, useState, type ReactElement } from 'react';
import { Search } from 'lucide-react';
import { editsOf, type CellChange, type WorkbookModel } from '../../../engine/browser';
import type { SheetDiff, WorkbookDiff } from '../../../shared/api/engine';
import type { CommentThread, KeyOutputPlacement } from '../../../shared/api/change-requests';
import type { KindKey } from '../../../shared/kinds';
import { findInComparison } from '../../../shared/api/versions';
import { call } from '../../api/call';
import { plural } from '../../format';
import { a1, cellKey, parseA1, type CellRange, type Selection } from '../sheet-grid/addresses';
import { AlsoDifferent, listsMore } from '../item-changes/AlsoDifferent';
import { ItemSections } from '../item-changes/ItemSections';
import { NotRecalculated } from './NotRecalculated';
import { workbookItemSections, type ItemChange } from '../item-changes/item-kinds';
import { Grid, type GridView } from '../sheet-grid/Grid';
import type { DecisionMark } from '../sheet-grid/GridCell';
import { CellInspector } from './CellInspector';
import { findLocally, placeMatches, type FindIn } from './find-in-sheet';
import { FindInSheet } from './FindInSheet';
import type { CopyCells } from '../sheet-grid/Grid';
import { rangeClip } from '../sheet-grid/range';
import { ChangeGroup } from './ChangeList';
import { Notices } from '../Notices';
import { OtherChanges } from '../other-changes/OtherChanges';
import { KNOWN_DIFF_PARTS, otherChanges } from '../other-changes/other-changes';
import { DiffToolbar } from './DiffToolbar';
import { changeItems, runKind, type Place } from './items';
import { SheetBanner, SheetStatusTag, SheetTabs, sheetKey } from './SheetChrome';
import { traceCell } from './trace';
import { RowMatchingLine } from './RowMatchingLine';
import type { PickRowKey } from './useRowKeyChoice';
import { rowMatchingOf } from './row-matching';
import { useChangeNavigation } from './useChangeNavigation';
import { useServerTrace, type ComparedVersions } from './useServerTrace';
import { useSheetWindows } from './useSheetWindows';
import { sideSpan } from './view-spans';

interface Props {
  diff: WorkbookDiff;
  /** the whole workbooks, where the comparison is not of stored versions */
  before?: WorkbookModel;
  after?: WorkbookModel;
  /** the stored versions compared: the sheet is drawn from windows, the whole workbooks unused */
  versions?: ComparedVersions;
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
  /** keeps the column a sheet's rows are matched by, named as the earlier version names the sheet; absent where it cannot be chosen */
  onPickRowKey?: PickRowKey;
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
  versions,
  threads = [],
  crId,
  canComment,
  onThreadsChanged,
  initialFocus,
  outputs,
  decisionMarks,
  traced = true,
  onPickRowKey,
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
  // what the grid shows of the sheet, kept with the sheet it is of
  const [view, setView] = useState<{ sheetIndex: number; view: GridView } | null>(null);
  const shown = view?.sheetIndex === sheetIndex ? view.view : null;
  const windows = versions ?? null;
  const beforeWindows = useSheetWindows({
    versionId: windows?.before ?? null,
    sheetName: sheet?.oldName,
    rows: sheet && shown ? sideSpan(sheet.rows, shown.rows, 'old') : null,
    cols: sheet && shown ? sideSpan(sheet.cols, shown.cols, 'old') : null,
  });
  const afterWindows = useSheetWindows({
    versionId: windows?.after ?? null,
    sheetName: sheet?.newName,
    rows: sheet && shown ? sideSpan(sheet.rows, shown.rows, 'new') : null,
    cols: sheet && shown ? sideSpan(sheet.cols, shown.cols, 'new') : null,
  });
  const beforeSheet = windows
    ? beforeWindows.sheet
    : sheet?.oldName
      ? before?.sheets.find((s) => s.name === sheet.oldName)
      : undefined;
  const afterSheet = windows
    ? afterWindows.sheet
    : sheet?.newName
      ? after?.sheets.find((s) => s.name === sheet.newName)
      : undefined;
  // a range copied from windows: the tiles it reaches on each side are fetched first
  const copyCells: CopyCells | undefined = windows
    ? async (cells) => {
        const on = (side: 'old' | 'new'): Selection[] =>
          cells.flat().filter((at): at is Selection => at?.side === side);
        const olds = on('old');
        const news = on('new');
        const [copiedBefore, copiedAfter] = await Promise.all([
          olds.length ? beforeWindows.cellsFor(olds) : undefined,
          news.length ? afterWindows.cellsFor(news) : undefined,
        ]);
        return rangeClip(cells, { before: copiedBefore, after: copiedAfter });
      }
    : undefined;
  const [finding, setFinding] = useState(false);
  // the sheets at hand are searched here; one drawn from windows has only some of its cells,
  // so the server searches it whole
  const sheetName = sheet?.newName ?? sheet?.oldName;
  const find: FindIn | undefined = !sheet
    ? undefined
    : windows && sheetName
      ? (words) =>
          call(findInComparison, {
            params: { a: windows.before, b: windows.after },
            // a request's comparison is searched as it was made: by the request's row keys
            query: {
              sheet: sheetName,
              q: words,
              ...(crId === undefined ? {} : { cr: String(crId) }),
            },
          }).then(({ matches, count, more }) => {
            const places = placeMatches(sheet, matches);
            // a cell found on both versions is drawn, and stepped to, once: with every match
            // listed, the cells drawn are the count
            const listedAll = !more && count === matches.length;
            return { places, count: listedAll ? places.length : count, more };
          })
      : windows
        ? undefined
        : (words) => Promise.resolve(findLocally(sheet, beforeSheet, afterSheet, words));
  const closeFind = (): void => {
    setFinding(false);
    document.querySelector<HTMLElement>('[data-testid="diff-grid"] td.sel')?.focus();
  };
  const cellsLoading = beforeWindows.loading || afterWindows.loading;
  const cellsError = afterWindows.error ?? beforeWindows.error;
  const uncertainRows = useMemo(() => {
    const matching = sheet ? rowMatchingOf(sheet) : null;
    return matching?.uncertain.length ? new Set(matching.uncertain) : undefined;
  }, [sheet]);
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
  // (in the page only where it has the whole workbooks; else on the server)
  const edits = useMemo(
    () => (!windows && before && after ? editsOf(before, after, diff) : null),
    [windows, before, after, diff],
  );
  const pageTrace = useMemo(() => {
    if (!traced || !selected || !sheet || !edits || !before || !after) return null;
    return traceCell({ selected, sheet, change: selectedChange, edits, before, after, outputs });
  }, [traced, selected, sheet, selectedChange, edits, before, after, outputs]);
  const serverTrace = useServerTrace({
    versions: traced ? windows : null,
    crId,
    sheet,
    selected,
    change: selectedChange,
  });
  const trace = windows ? serverTrace : pageTrace;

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
            {cellsLoading ? (
              <output className="tiny muted" data-testid="cells-loading">
                Loading cells…
              </output>
            ) : null}
            {runRange ? (
              <span className="tag run-tag" data-testid="run-range">
                {runRange.range} · {plural(runRange.count, 'cell')}
              </span>
            ) : null}
            {find ? (
              <button
                type="button"
                className="btn sm ghost"
                aria-label="Find in this sheet"
                aria-keyshortcuts="Control+F Meta+F"
                title="Find in this sheet (Ctrl+F or ⌘F on the grid)"
                onClick={() => setFinding(true)}
              >
                <Search size={14} />
              </button>
            ) : null}
            {selected ? (
              <span className="mono muted">
                {selected.side === 'old' ? 'was ' : ''}
                {a1(selected.r, selected.c)}
              </span>
            ) : null}
          </div>
          <SheetBanner sheet={sheet} />
          <RowMatchingLine
            sheet={sheet}
            onPickKey={
              onPickRowKey && sheet.oldName !== undefined
                ? (column) => onPickRowKey(sheet.oldName ?? '', column)
                : undefined
            }
            saved={sheet.oldName === undefined ? undefined : onPickRowKey?.saved(sheet.oldName)}
          />
          {cellsError ? (
            <div className="row-matching warn" role="alert" data-testid="cells-error">
              Some cells could not be loaded: {cellsError} Scroll to try again.
            </div>
          ) : null}
          {/* asked again by itself once the server says: said politely, kept in the page so it is
              heard as it comes, and taking no room while there is nothing to say */}
          <output className="row-matching cells-busy" data-testid="cells-busy">
            {windows && !cellsError && (afterWindows.serverBusy || beforeWindows.serverBusy)
              ? 'Loading… (the server is busy)'
              : ''}
          </output>
          {find && finding ? (
            <FindInSheet
              // a fresh search per sheet
              key={`find ${sheetIndex}`}
              find={find}
              onGo={nav.reveal}
              onClose={closeFind}
            />
          ) : null}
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
            scrollPage={nav.scrollPage}
            uncertainRows={uncertainRows}
            copyCells={copyCells}
            onFind={
              find
                ? () => {
                    setFinding(true);
                    // already open: back to its box
                    document.querySelector<HTMLElement>('[data-testid="find-bar"] input')?.focus();
                  }
                : undefined
            }
            onView={windows ? (next) => setView({ sheetIndex, view: next }) : undefined}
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
              tiles={
                windows
                  ? {
                      before: beforeWindows.stateOf,
                      after: afterWindows.stateOf,
                      retry: () => {
                        beforeWindows.retry();
                        afterWindows.retry();
                      },
                      whole: { before: beforeWindows, after: afterWindows },
                    }
                  : undefined
              }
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
