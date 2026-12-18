/**
 * The line under a compared sheet's name that says how its rows were matched (R3), and, where the
 * choice can be kept with the file, lets the person name the column that keys the rows (E5).
 */
import { useState, type ReactElement } from 'react';
import type { SheetDiff } from '../../../engine/browser';
import { plural } from '../../format';
import { WHY_NOT_USED } from './key-reasons';
import {
  columnName,
  movedRowsOf,
  rowMatchingOf,
  type KeyColumn,
  type RowMatching,
} from './row-matching';

function capitalised(text: string): string {
  return text.charAt(0).toUpperCase() + text.slice(1);
}

/**
 * Rows are paired keeping their order, by key as by content: a record that changed place is shown
 * as removed where it was and added where it is now, and an edit inside it is not listed. Said
 * whenever rows are shown both removed and added, so "matched by Lease ID" claims no more than that.
 */
function reordered(sheet: SheetDiff): string {
  const moves = movedRowsOf(sheet);
  const edited = moves.filter((move) => move.edited).length;
  const movedText = moves.length
    ? ` ${plural(moves.length, 'row')} moved${edited ? `, ${edited} of them edited` : ''}: each is shown as removed where it was and added where it is now, marked “moved” in the list of changes.`
    : '';
  // rows removed and added that the engine did not pair may still be the same records
  const removed = sheet.rows.filter((entry) => entry.new === null).length - moves.length;
  const added = sheet.rows.filter((entry) => entry.old === null).length - moves.length;
  const unpaired =
    removed > 0 && added > 0
      ? ` Rows are matched keeping their order, so a row that changed place shows as removed where it was and added where it is now: the ${plural(removed, 'row')} removed and ${added} added here may be the same records, moved, and an edit inside one is not listed as a change.`
      : '';
  return movedText + unpaired;
}

/** The column kept with the file for this sheet: as saved when known, else as the comparison says. */
function chosenColumn(matching: RowMatching, saved: number | null | undefined): number | null {
  if (saved !== undefined) return saved;
  if (matching.key?.named) return matching.key.column;
  return matching.keyNotUsed?.column ?? null;
}

function said(matching: RowMatching, sheet: SheetDiff, saved: number | null | undefined): string {
  if (matching.by === 'position') {
    return 'Some rows were matched by their place on the sheet, not by what they hold: comparing them all would take too long. A change listed here may compare two rows that do not belong together.';
  }
  const { key, keyNotUsed } = matching;
  const how = key
    ? `Rows matched by ${columnName(key)}${key.named ? ', as chosen for this sheet.' : ': no value is in it twice.'}`
    : 'Rows matched by what they hold.';
  const notUsed = keyNotUsed
    ? ` ${capitalised(columnName(keyNotUsed))} was chosen to match rows, but ${WHY_NOT_USED[keyNotUsed.why]}, so it was not used.`
    : '';
  // kept with the file, yet not named by this comparison (made before it was chosen, or without it)
  const unmentioned =
    typeof saved === 'number' && key?.column !== saved && keyNotUsed?.column !== saved
      ? ` ${capitalised(columnName({ column: saved, header: '' }))} is chosen for this sheet, but this comparison was made without it.`
      : '';
  const count = matching.uncertain.length;
  const uncertain = count
    ? ` ${plural(count, 'row')} could also be matched another way: they are marked “?” beside their number. Check those changes against the earlier version.`
    : '';
  return how + notUsed + unmentioned + reordered(sheet) + uncertain;
}

/** A column offered in the picker, and whether it is the one chosen though not used. */
interface Offered extends KeyColumn {
  unused: boolean;
}

/**
 * What can be picked: each column that could key the rows, and always the one chosen, so a key
 * kept with the file can be seen and cleared even when it keys nothing. A column the comparison
 * says pairs nothing is offered only as the one chosen.
 */
function offeredColumns(matching: RowMatching, chosen: number | null): Offered[] {
  const { key, keyNotUsed } = matching;
  const offered: Offered[] = matching.keyable
    .filter((column) => column.column !== keyNotUsed?.column || column.column === chosen)
    .map(({ column, header }) => ({ column, header, unused: column === keyNotUsed?.column }));
  if (chosen !== null && !offered.some((c) => c.column === chosen)) {
    const known = [key, keyNotUsed].find((c) => c?.column === chosen);
    offered.push({
      column: chosen,
      header: known?.header ?? '',
      unused: !(key?.named && key.column === chosen),
    });
  }
  return offered;
}

function KeyPicker({
  matching,
  chosenColumn: chosenNow,
  onPickKey,
}: {
  matching: RowMatching;
  chosenColumn: number | null;
  onPickKey: (column: number | null) => Promise<void>;
}): ReactElement {
  const [saving, setSaving] = useState(false);
  const [failure, setFailure] = useState<string | null>(null);
  const chosen = chosenNow === null ? '' : String(chosenNow);
  const offered = offeredColumns(matching, chosenNow);
  const pick = (value: string): void => {
    setSaving(true);
    setFailure(null);
    onPickKey(value === '' ? null : Number(value))
      .catch((error: unknown) => {
        setFailure(error instanceof Error ? error.message : 'Something went wrong.');
      })
      .finally(() => setSaving(false));
  };
  return (
    <span className="row-key-picker">
      <label>
        Match rows by{' '}
        <select
          value={chosen}
          disabled={saving}
          onChange={(e) => pick(e.target.value)}
          data-testid="row-key-picker"
        >
          {/* nothing kept with the file: the line says how the rows were matched then */}
          <option value="">No column chosen</option>
          {offered.map((column) => (
            <option key={column.column} value={String(column.column)}>
              {capitalised(columnName(column))}
              {column.unused ? ': chosen, not used' : ''}
            </option>
          ))}
        </select>
      </label>
      {failure ? (
        <span role="alert" className="row-key-failure">
          The choice was not saved: {failure}
        </span>
      ) : null}
    </span>
  );
}

export function RowMatchingLine({
  sheet,
  onPickKey,
  saved,
}: {
  sheet: SheetDiff;
  /** keeps the column chosen to key this sheet's rows (null: none); absent where it cannot be kept */
  onPickKey?: (column: number | null) => Promise<void>;
  /** the column kept with the file for this sheet (null: none); undefined while not known */
  saved?: number | null;
}): ReactElement | null {
  const matching = rowMatchingOf(sheet);
  if (!matching) return null;
  const chosen = chosenColumn(matching, saved);
  const text = said(matching, sheet, saved);
  const warn =
    matching.by === 'position' ||
    matching.uncertain.length > 0 ||
    matching.keyNotUsed !== null ||
    reordered(sheet) !== '';
  // a key kept with the file is always shown, so it can be cleared, even when nothing else keys
  const choosable = matching.keyable.length > 0 || chosen !== null;
  return (
    <div className={`row-matching ${warn ? 'warn' : ''}`} role="note">
      <span data-testid="row-matching">{text}</span>
      {onPickKey && choosable ? (
        <KeyPicker matching={matching} chosenColumn={chosen} onPickKey={onPickKey} />
      ) : null}
    </div>
  );
}
