/** The editor's formula bar: the selected cell's address and input, and inserting or deleting its row. */
import { useEffect, useRef, type ReactElement } from 'react';
import { Rows3, Trash2 } from 'lucide-react';
import { a1, type Selection } from '../../components/sheet-grid/addresses';
import { blockOf } from './pasted-block';

export function FormulaBar({
  selected,
  focusOn,
  text,
  onText,
  onCommit,
  onLeave,
  onRevert,
  onShiftRows,
  onPasteBlock,
  describedBy,
  held = false,
}: {
  selected: Selection | null;
  /** the cell being typed into: a new one takes the focus to the input */
  focusOn: Selection | null;
  text: string;
  onText: (text: string) => void;
  /** keep what was typed; `moveDown` for Enter, which moves to the cell below as Excel does */
  onCommit: (moveDown: boolean) => void;
  /** the bar lost the focus: what it holds is kept in its cell, as Excel keeps it */
  onLeave: () => void;
  /** put back what the cell held before typing */
  onRevert: () => void;
  onShiftRows: (at: number, delta: 1 | -1) => void;
  /** a pasted block of cells (tabs and lines), to spread across cells rather than type into one */
  onPasteBlock: (block: string[][]) => void;
  /** the id of what the server said about this cell's input, when it refused it */
  describedBy?: string;
  /** typing waits (TypingHeld): the cell can be selected and read, not changed */
  held?: boolean;
}): ReactElement {
  const inputRef = useRef<HTMLInputElement>(null);
  useEffect(() => {
    if (focusOn) inputRef.current?.focus();
  }, [focusOn]);
  return (
    <div className="formula-bar">
      <span className="addr" data-testid="formula-bar-addr">
        {selected ? a1(selected.r, selected.c) : '—'}
      </span>
      <input
        ref={inputRef}
        className="input"
        disabled={!selected}
        readOnly={held}
        value={text}
        aria-label="Cell value or formula"
        aria-describedby={describedBy}
        aria-invalid={describedBy ? true : undefined}
        onChange={(e) => onText(e.target.value)}
        onBlur={onLeave}
        onPaste={(e) => {
          const block = blockOf(e.clipboardData.getData('text/plain'));
          if (!block) return;
          e.preventDefault();
          onPasteBlock(block);
        }}
        onKeyDown={(e) => {
          // Enter that ends an input method's composition (Japanese, Chinese…) picks the characters,
          // and does not enter the cell
          if (e.key === 'Enter' && !e.nativeEvent.isComposing) {
            e.preventDefault();
            onCommit(true);
          }
          if (e.key === 'Escape' && selected) onRevert();
        }}
        placeholder={selected ? 'Value or =formula, then Enter' : 'Select a cell'}
        data-testid="formula-input"
      />
      <button
        type="button"
        className="btn sm"
        disabled={!selected || held}
        onClick={() => onCommit(false)}
        data-testid="apply-cell"
      >
        Apply
      </button>
      <span style={{ width: 1, height: 24, background: 'var(--border)' }} />
      <button
        type="button"
        className="btn sm"
        disabled={!selected || held}
        onClick={() => {
          if (selected) onShiftRows(selected.r, 1);
        }}
        title="Insert a row above the selected cell"
        data-testid="insert-row"
      >
        <Rows3 size={13} /> Insert row
      </button>
      <button
        type="button"
        className="btn sm"
        disabled={!selected || held}
        onClick={() => {
          if (selected) onShiftRows(selected.r, -1);
        }}
        title="Delete the selected row"
      >
        <Trash2 size={13} /> Delete row
      </button>
    </div>
  );
}
