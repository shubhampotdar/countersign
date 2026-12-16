/**
 * Putting edits on a newer version of the draft: the places the person edited that the newer
 * version also changed. Those are never written over without asking: each is shown with both
 * values, and the person keeps theirs or takes the newer version's before anything is put on it.
 */
import type { DocModel, WorkbookModel } from '../../../engine/browser';
import { a1 } from '../../components/sheet-grid/addresses';
import { copySheets, rawInput, replayRows, type RowEdit, type TypedCells } from './sheet-edits';

/** One place both changed: what it held, what the newer version holds, and what was typed. */
export interface BothChanged {
  /** the place, as the editor keys it (a sheet and cell, or a paragraph's index) */
  readonly place: string;
  /** its name for a person: "Inputs!B3", "Paragraph 4" */
  readonly name: string;
  readonly was: string;
  readonly theirs: string;
  readonly yours: string;
}

/** A typed cell's place, as the sheet editor keys it. */
export function cellPlace(sheet: string, key: string): string {
  return JSON.stringify([sheet, key]);
}

/**
 * The cells typed that the newer version changed too. Both versions are read with the person's own
 * row inserts and deletes replayed, so a cell is compared with the same cell in each; one the newer
 * version set to just what was typed is no clash.
 */
export function sheetBothChanged(
  typed: TypedCells,
  rowEdits: readonly RowEdit[],
  editedOn: WorkbookModel,
  newer: WorkbookModel,
): BothChanged[] {
  const before = replayRows(copySheets(editedOn), rowEdits);
  const after = replayRows(copySheets(newer), rowEdits);
  const found: BothChanged[] = [];
  for (const [sheet, cells] of Object.entries(typed)) {
    const was = before.find((s) => s.name === sheet);
    const now = after.find((s) => s.name === sheet);
    for (const [key, yours] of Object.entries(cells)) {
      const wasInput = rawInput(was?.cells[key]);
      const theirs = rawInput(now?.cells[key]);
      if (theirs === wasInput || theirs === yours) continue;
      const [r, c] = key.split(':').map(Number);
      found.push({
        place: cellPlace(sheet, key),
        name: `${sheet}!${a1(r, c)}`,
        was: wasInput,
        theirs,
        yours,
      });
    }
  }
  return found;
}

/** The paragraphs edited that the newer version changed too, by their place in the document. */
export function docBothChanged(
  edits: ReadonlyMap<number, string>,
  editedOn: DocModel,
  newer: DocModel,
): BothChanged[] {
  const found: BothChanged[] = [];
  for (const [index, yours] of edits) {
    const was = editedOn.blocks[index]?.text ?? '';
    const theirs = newer.blocks[index]?.text ?? '';
    if (theirs === was || theirs === yours) continue;
    found.push({ place: String(index), name: `Paragraph ${index + 1}`, was, theirs, yours });
  }
  return found;
}
