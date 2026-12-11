/**
 * A save owns exactly the edits it sent. When it turns out to have gone through while the person
 * kept typing, what is left to save is what they typed since: each place whose wording or input
 * is not what was sent (a place typed again, a place new since), and each place sent and since
 * put back to what it was (which the new version no longer has). Rows inserted or deleted since
 * the save shift the cells it sent, as they shifted what was typed.
 */
import type { RowEdit, TypedCells } from './sheet-edits';
import { shiftTyped } from './sheet-edits';

/** A workbook's edits as the editor keeps them and a save sends them. */
export interface SheetEditsNow {
  typed: TypedCells;
  rowEdits: readonly RowEdit[];
  message: string;
  /**
   * what each place typed held before it was edited, as a save sends it: put back since, a place
   * is offered as this even when the editor has reopened on the version the save made
   */
  before?: TypedCells;
}

/** A document's edits: each changed paragraph's wording, by its index. */
export interface DocEditsNow {
  blocks: readonly (readonly [number, string])[];
  message: string;
  /** each sent paragraph's wording before it was edited (see SheetEditsNow.before) */
  before?: readonly (readonly [number, string])[];
}

/** The note typed for the save is the save's: kept only if it was changed since. */
const messageSince = (sent: string, now: string): string => (now === sent ? '' : now);

const sameRowEdit = (a: RowEdit, b: RowEdit): boolean =>
  a.kind === b.kind && a.sheet === b.sheet && a.row === b.row;

/**
 * What is left to save of a workbook's edits once `sent` was saved. `originalAt` is what a cell
 * held before any edit, where it is now (rows inserted or deleted since moved it).
 */
export function sheetEditsSince(
  sent: SheetEditsNow,
  now: SheetEditsNow,
  originalAt: (sheet: string, key: string) => string,
): SheetEditsNow {
  // the rows changed since: those after the ones the save sent, which were changed first
  const sentFirst =
    sent.rowEdits.length <= now.rowEdits.length &&
    sent.rowEdits.every((edit, i) => sameRowEdit(edit, now.rowEdits[i]));
  const rowsSince = sentFirst ? now.rowEdits.slice(sent.rowEdits.length) : [...now.rowEdits];
  // where the cells the save sent are now
  const sentNow: Record<string, Record<string, string>> = {};
  for (const [sheet, cells] of Object.entries(sent.typed)) sentNow[sheet] = { ...cells };
  // and what they held before, moved the same way
  const beforeNow: Record<string, Record<string, string>> = {};
  for (const [sheet, cells] of Object.entries(sent.before ?? {})) beforeNow[sheet] = { ...cells };
  for (const edit of rowsSince) {
    const delta = edit.kind === 'insertRow' ? 1 : -1;
    sentNow[edit.sheet] = shiftTyped(sentNow[edit.sheet] ?? {}, edit.row, delta);
    beforeNow[edit.sheet] = shiftTyped(beforeNow[edit.sheet] ?? {}, edit.row, delta);
  }
  const typed: Record<string, Record<string, string>> = {};
  const add = (sheet: string, key: string, input: string): void => {
    typed[sheet] = { ...typed[sheet], [key]: input };
  };
  for (const [sheet, cells] of Object.entries(now.typed)) {
    for (const [key, input] of Object.entries(cells)) {
      if (sentNow[sheet]?.[key] !== input) add(sheet, key, input);
    }
  }
  // sent, then put back to what it was before: the new version has what was sent there
  for (const [sheet, cells] of Object.entries(sentNow)) {
    for (const key of Object.keys(cells)) {
      if (now.typed[sheet]?.[key] === undefined)
        add(sheet, key, beforeNow[sheet]?.[key] ?? originalAt(sheet, key));
    }
  }
  return { typed, rowEdits: rowsSince, message: messageSince(sent.message, now.message) };
}

/** What is left to save of a document's edits once `sent` was saved. */
export function docEditsSince(
  sent: DocEditsNow,
  now: DocEditsNow,
  originalAt: (index: number) => string,
): DocEditsNow {
  const sentBlocks = new Map(sent.blocks);
  const nowBlocks = new Map(now.blocks);
  const beforeBlocks = new Map(sent.before ?? []);
  const blocks: [number, string][] = [];
  for (const [index, text] of nowBlocks)
    if (sentBlocks.get(index) !== text) blocks.push([index, text]);
  for (const index of sentBlocks.keys()) {
    if (!nowBlocks.has(index)) blocks.push([index, beforeBlocks.get(index) ?? originalAt(index)]);
  }
  return { blocks, message: messageSince(sent.message, now.message) };
}

/** Whether any edit is left to save (a note alone is not saved). */
export function anySince(edits: SheetEditsNow | DocEditsNow): boolean {
  if ('blocks' in edits) return edits.blocks.length > 0;
  return (
    Object.values(edits.typed).some((cells) => Object.keys(cells).length > 0) ||
    edits.rowEdits.length > 0
  );
}
