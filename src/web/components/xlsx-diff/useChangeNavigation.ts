/**
 * Where the reader is in a workbook diff: the sheet shown, the selected cell,
 * the current change-list entry, and the moves between them (open an entry,
 * Previous/Next and the j/k keys, follow a driver, arrive at a linked cell).
 */
import { useEffect, useMemo, useRef, useState } from 'react';
import type { DriverRef, SheetDiff } from '../../../engine/browser';
import type { KindKey } from '../../../shared/kinds';
import type { Selection } from '../sheet-grid/addresses';
import { heldModifier, isTyping } from '../../keyboard';
import {
  itemAt,
  navigableItems,
  selectionFor,
  stepIndex,
  type ChangeItem,
  type Place,
} from './items';

/** Keys that step through the changes, as in other review tools. */
const NEXT_KEYS = new Set(['j', 'n']);
const PREVIOUS_KEYS = new Set(['k', 'p']);

/** Added and removed sheets are shown whole; there is no cell to select on them. */
function showsWholeSheet(sheet: SheetDiff): boolean {
  return sheet.status === 'added' || sheet.status === 'removed';
}

export interface ChangeNavigation {
  sheetIndex: number;
  selected: Selection | null;
  /** a new object each time the grid should scroll to the selection */
  scrollTarget: Selection | null;
  /** whether `scrollTarget` was revealed (a cell found by Find), to be brought into the page's view too */
  scrollPage: boolean;
  current: ChangeItem | null;
  /** what Previous/Next steps through, and where the current entry is in it (-1: not in it) */
  steps: ChangeItem[];
  position: number;
  open: (item: ChangeItem) => void;
  step: (direction: 1 | -1) => void;
  openDriver: (driver: DriverRef) => void;
  selectCell: (selection: Selection) => void;
  showSheet: (sheetIndex: number) => void;
  /** a cell named elsewhere (an item change's place), on the later version */
  goTo: (place: Place) => void;
  /** a cell of the sheet shown, selected and scrolled to, whatever change list entry is current */
  reveal: (selection: Selection) => void;
  clearCurrent: () => void;
}

export function useChangeNavigation({
  sheets,
  items,
  active,
  initialFocus,
}: {
  sheets: SheetDiff[];
  items: ChangeItem[];
  active: ReadonlySet<KindKey>;
  /** a cell to arrive at (from a link, a comment or a driver on another page) */
  initialFocus: Place | null | undefined;
}): ChangeNavigation {
  const firstChanged = Math.max(
    0,
    sheets.findIndex((s) => s.status !== 'unchanged'),
  );
  const [sheetIndex, setSheetIndex] = useState(firstChanged);
  const [selected, setSelected] = useState<Selection | null>(null);
  const [scrollTarget, setScrollTarget] = useState<Selection | null>(null);
  const [scrollPage, setScrollPage] = useState(false);
  const [current, setCurrent] = useState<ChangeItem | null>(null);

  const steps = useMemo(() => navigableItems(items, active), [items, active]);
  const position = current ? steps.indexOf(current) : -1;

  const jumpTo = (index: number, selection: Selection | null, page = false): void => {
    setSheetIndex(index);
    setSelected(selection);
    setScrollTarget(selection);
    setScrollPage(page);
  };
  const open = (item: ChangeItem): void => {
    setCurrent(item);
    jumpTo(item.sheetIndex, selectionFor(item, sheets));
  };
  /**
   * Opens the entry holding a cell asked for by name (a link, a comment, a driver). A run of
   * changes stays the list's current entry, but the cell selected is the one asked for, not the
   * run's first: on a wide sheet that can be a hundred columns away.
   */
  const openAt = (item: ChangeItem, place: Place): void => {
    if (item.type !== 'run') {
      open(item);
      return;
    }
    setCurrent(item);
    jumpTo(item.sheetIndex, { r: place.r, c: place.c, side: 'new' });
  };
  const step = (direction: 1 | -1): void => {
    if (!steps.length) return;
    open(steps[stepIndex(position, direction, steps.length)]);
  };
  const openDriver = (driver: DriverRef): void => {
    if (!driver.focus) return;
    const item = itemAt(items, sheets, driver.focus);
    if (item) openAt(item, driver.focus);
  };

  // the key handler is attached once and always calls the latest `step`
  const latestStep = useRef(step);
  useEffect(() => {
    latestStep.current = step;
  });
  useEffect(() => {
    const onKey = (e: KeyboardEvent): void => {
      if (isTyping(e.target) || heldModifier(e)) return;
      if (NEXT_KEYS.has(e.key)) {
        e.preventDefault();
        latestStep.current(1);
      }
      if (PREVIOUS_KEYS.has(e.key)) {
        e.preventDefault();
        latestStep.current(-1);
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, []);

  // arrive at the requested cell on first render, and again whenever a different one is requested
  const focusKey = initialFocus
    ? `${initialFocus.sheet}|${initialFocus.r}|${initialFocus.c}|${initialFocus.side ?? 'new'}`
    : null;
  const [arrivedAt, setArrivedAt] = useState<string | null>(null);
  if (focusKey !== arrivedAt) {
    setArrivedAt(focusKey);
    if (initialFocus) arrive({ ...initialFocus, side: initialFocus.side ?? 'new' });
  }
  function arrive(place: Place & { side: Selection['side'] }): void {
    const index = sheets.findIndex(
      (s) => (place.side === 'old' ? s.oldName : s.newName) === place.sheet,
    );
    if (index < 0) return;
    const item = itemAt(items, sheets, place);
    if (item) {
      openAt(item, place);
      return;
    }
    // a cell that did not change: show it, with no entry of the list current
    setCurrent(null);
    jumpTo(
      index,
      showsWholeSheet(sheets[index]) ? null : { r: place.r, c: place.c, side: place.side },
    );
  }

  return {
    sheetIndex,
    selected,
    scrollTarget,
    scrollPage,
    current,
    steps,
    position,
    open,
    step,
    openDriver,
    selectCell: setSelected,
    showSheet: (index) => {
      setSheetIndex(index);
      setSelected(null);
    },
    clearCurrent: () => setCurrent(null),
    goTo: (place) => arrive({ ...place, side: place.side ?? 'new' }),
    reveal: (selection) => jumpTo(sheetIndex, selection, true),
  };
}
