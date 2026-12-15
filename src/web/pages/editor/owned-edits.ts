/**
 * One rule for both editors: a save whose outcome is not known owns what it sent. Until the outcome
 * is known, Discard and Undo act only on what was typed since the send, and a place that was sent
 * changes only by typing over it. Undo can never turn a sent edit into an edit back, which the next
 * save would then write. Once the outcome is known (`sent` is null), they act on every edit not
 * saved.
 *
 * Places are keyed as each editor keys them: a paragraph's index, a cell's key on one sheet.
 */

/** Each edited place, with what it holds now. */
export type PlaceEdits<K> = ReadonlyMap<K, string>;

/** What Discard leaves: what the save still in question sent, or nothing once the outcome is known. */
export function discarded<K>(sent: PlaceEdits<K> | null): Map<K, string> {
  return new Map(sent ?? []);
}

/** Whether Discard would change anything. */
export function canDiscard<K>(edits: PlaceEdits<K>, sent: PlaceEdits<K> | null): boolean {
  const keep = sent ?? new Map<K, string>();
  if (edits.size !== keep.size) return true;
  for (const [place, text] of edits) if (keep.get(place) !== text) return true;
  return false;
}

/**
 * What Undo at `place` leaves: the place as the save in question sent it (or unedited, if it sent
 * nothing there), or unedited once the outcome is known.
 */
export function undone<K>(
  edits: PlaceEdits<K>,
  sent: PlaceEdits<K> | null,
  place: K,
): Map<K, string> {
  const next = new Map(edits);
  const kept = sent?.get(place);
  if (kept === undefined) next.delete(place);
  else next.set(place, kept);
  return next;
}

/** Whether Undo at `place` would change anything: only what was typed there since the send. */
export function canUndo<K>(edits: PlaceEdits<K>, sent: PlaceEdits<K> | null, place: K): boolean {
  return edits.get(place) !== sent?.get(place);
}

/** The words on Discard: while a save is in question, it says what it takes back. */
export function discardLabel(pending: boolean): string {
  return pending ? 'Discard changes since saving' : 'Discard';
}

/** The words on Undo for one place ("cell", "paragraph"). */
export function undoLabel(place: string, pending: boolean): string {
  return pending ? `Undo changes to this ${place} since saving` : `Undo changes to this ${place}`;
}
