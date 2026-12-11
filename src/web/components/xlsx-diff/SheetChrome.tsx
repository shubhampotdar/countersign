/** What frames the sheet shown in the workbook diff: its status tag, its banner and the sheet tabs. */
import type { ReactElement } from 'react';
import { FileMinus2, FilePlus2, Minus, Pencil, Plus } from 'lucide-react';
import type { SheetDiff } from '../../../engine/browser';

const NOT_KNOWN_EDITS = 'Number of changes not known';

/** A sheet is named by its new name, or its old one if it was removed. */
function sheetName(sheet: SheetDiff): string | undefined {
  return sheet.newName ?? sheet.oldName;
}

/** Old names are unique among the old sheets and new names among the new, so the pair names a sheet. */
export function sheetKey(sheet: SheetDiff): string {
  return `${sheet.oldName ?? ''}>${sheet.newName ?? ''}`;
}

export function SheetStatusTag({ sheet }: { sheet: SheetDiff }): ReactElement | null {
  if (sheet.status === 'renamed') {
    return <span className="tag sheet">renamed from “{sheet.oldName}”</span>;
  }
  if (sheet.status === 'added') return <span className="tag ok">new sheet</span>;
  if (sheet.status === 'removed') return <span className="tag bad">sheet removed</span>;
  return null;
}

export function SheetBanner({ sheet }: { sheet: SheetDiff }): ReactElement | null {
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

function SheetStatusIcon({ status }: { status: SheetDiff['status'] }): ReactElement | null {
  if (status === 'added') return <Plus size={12} color="#1b6b33" />;
  if (status === 'removed') return <Minus size={12} color="#8a241c" />;
  if (status === 'renamed') return <Pencil size={11} color="#1d5fa8" />;
  return null;
}

/**
 * The badge on a sheet tab: the engine's count of what someone did on the sheet (every cell change
 * but recalculated values, and every line), else its recalculated cells. A question mark when the
 * answer does not carry the count: the tab says it is not known rather than guessing.
 */
function ChangeCountDot({ sheet }: { sheet: SheetDiff }): ReactElement | null {
  const { edits } = sheet.counts;
  if (edits === undefined) {
    return (
      <span className="dot" title={NOT_KNOWN_EDITS}>
        <span aria-hidden>?</span>
        <span className="sr-only">{NOT_KNOWN_EDITS}</span>
      </span>
    );
  }
  if (edits > 0) return <span className="dot">{edits.toLocaleString('en-US')}</span>;
  if (sheet.counts.recalc > 0) {
    return (
      <span className="dot quiet" title="Recalculated only">
        {sheet.counts.recalc.toLocaleString('en-US')}
      </span>
    );
  }
  return null;
}

export function SheetTabs({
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
          aria-pressed={index === shown}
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
