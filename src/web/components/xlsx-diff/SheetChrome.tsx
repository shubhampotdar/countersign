/** What frames the sheet shown in the workbook diff: its status tag, its banner and the sheet tabs. */
import type { ReactElement } from 'react';
import { FileMinus2, FilePlus2, Minus, Pencil, Plus } from 'lucide-react';
import type { SheetDiff } from '../../../engine/browser';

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
