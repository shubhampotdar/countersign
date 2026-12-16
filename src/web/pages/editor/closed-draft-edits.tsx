/**
 * Edits kept for a draft that has since closed (merged, or discarded) can never be saved to it.
 * They are not left kept and unnamed: the page says they are here and what they are, and offers
 * to copy them or download them as text (to put on another draft by hand), or to discard them.
 */
import { useState, type ReactElement } from 'react';
import { Copy, Download, Trash2 } from 'lucide-react';
import type { FileKind } from '../../../shared/api/engine';
import { a1 } from '../../components/sheet-grid/addresses';
import { ConfirmDialog } from '../../components/ConfirmDialog';
import { saveFile } from '../../save-file';
import { keepEdits, readKeptEdits } from './kept-edits';

const isRecord = (value: unknown): value is Record<string, unknown> =>
  typeof value === 'object' && value !== null;

/** A workbook's row inserts and deletes, as kept: what reads as one, said; anything else, none. */
function rowLines(rowEdits: unknown): string[] {
  if (!Array.isArray(rowEdits)) return [];
  return rowEdits.flatMap((edit: unknown) => {
    if (!isRecord(edit) || typeof edit.sheet !== 'string' || typeof edit.row !== 'number')
      return [];
    if (edit.kind === 'insertRow') return [`Inserted a row above row ${edit.row} on ${edit.sheet}`];
    if (edit.kind === 'deleteRow') return [`Deleted row ${edit.row} on ${edit.sheet}`];
    return [];
  });
}

/** A workbook's typed cells, as kept (sheet, then "row:column"), each by its address. */
function cellLines(typed: unknown): string[] {
  if (!isRecord(typed)) return [];
  return Object.entries(typed).flatMap(([sheet, cells]) =>
    isRecord(cells)
      ? Object.entries(cells).map(([key, input]) => {
          const [r, c] = key.split(':').map(Number);
          return `${sheet}!${a1(r, c)}: ${String(input)}`;
        })
      : [],
  );
}

/** The edits as lines of text a person can read and put on another draft by hand. */
export function editsAsText(kind: FileKind, edits: unknown): string[] {
  if (!isRecord(edits)) return [];
  if (kind === 'xlsx') return [...rowLines(edits.rowEdits), ...cellLines(edits.typed)];
  if (!Array.isArray(edits.blocks)) return [];
  return edits.blocks.flatMap((block: unknown) =>
    Array.isArray(block) && typeof block[0] === 'number'
      ? [`Paragraph ${block[0] + 1}: ${String(block[1])}`]
      : [],
  );
}

export function KeptForClosedDraft({
  draftId,
  draftName,
  kind,
}: {
  draftId: number;
  draftName: string;
  kind: FileKind;
}): ReactElement | null {
  const [lines, setLines] = useState(() => {
    const kept = readKeptEdits<unknown>(draftId, kind);
    return kept ? editsAsText(kind, kept.edits) : [];
  });
  const [copied, setCopied] = useState<'copied' | 'refused' | null>(null);
  const [asking, setAsking] = useState(false);
  if (lines.length === 0) return null;
  const text = `Unsaved edits to the draft “${draftName}”\n\n${lines.join('\n')}\n`;
  const count = `${lines.length} unsaved ${lines.length === 1 ? 'edit' : 'edits'}`;
  return (
    <div className="banner warn mb" data-testid="kept-for-closed">
      <div className="grow">
        <p>
          This browser still keeps your {count} to this draft, but the draft is closed, so they can
          no longer be saved to it. Copy them or download them to put them on another draft, or
          discard them.
        </p>
        {copied === 'copied' ? <output>Copied.</output> : null}
        {copied === 'refused' ? (
          <output>The browser would not copy them: download them instead.</output>
        ) : null}
      </div>
      <button
        type="button"
        className="btn sm"
        onClick={() => {
          navigator.clipboard.writeText(text).then(
            () => setCopied('copied'),
            () => setCopied('refused'),
          );
        }}
      >
        <Copy size={13} /> Copy them
      </button>
      <button
        type="button"
        className="btn sm"
        onClick={() =>
          saveFile(new File([text], `${draftName} - unsaved edits.txt`, { type: 'text/plain' }))
        }
      >
        <Download size={13} /> Download them
      </button>
      <button type="button" className="btn sm" onClick={() => setAsking(true)}>
        <Trash2 size={13} /> Discard them
      </button>
      {asking ? (
        <ConfirmDialog
          title="Discard these edits?"
          confirmLabel="Discard them"
          onConfirm={() => {
            keepEdits(draftId, null);
            setAsking(false);
            setLines([]);
          }}
          onCancel={() => setAsking(false)}
          testId="discard-kept-for-closed"
        >
          <p>
            Your {count} to “{draftName}” are forgotten in this browser. This cannot be undone.
          </p>
        </ConfirmDialog>
      ) : null}
    </div>
  );
}
