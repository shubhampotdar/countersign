/**
 * The line under a compared sheet's name that says how its rows were matched (R3), and, where the
 * choice can be kept with the file, lets the person name the column that keys the rows (E5).
 */
import { useState, type ReactElement } from 'react';
import type { SheetDiff } from '../../../engine/browser';
import { plural } from '../../format';
import { colLetters } from '../sheet-grid/addresses';
import { rowMatchingOf, type KeyColumn, type RowMatching } from './row-matching';

/** A column as the person knows it: by its heading, and where it is. */
function columnName({ column, header }: KeyColumn): string {
  return header ? `${header} (column ${colLetters(column)})` : `column ${colLetters(column)}`;
}

function capitalised(text: string): string {
  return text.charAt(0).toUpperCase() + text.slice(1);
}

/** Why a column the person chose was not used to match the rows. */
const WHY_NOT_USED: Record<NonNullable<RowMatching['keyNotUsed']>['why'], string> = {
  repeats: 'a value is in it twice',
  empty: 'some rows have nothing in it',
  missing: 'one of the versions has nothing in it',
  unmatched: 'no value in it is in both versions',
};

function said(matching: RowMatching): string {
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
  const count = matching.uncertain.length;
  const uncertain = count
    ? ` ${plural(count, 'row')} could also be matched another way: they are marked “?” beside their number. Check those changes against the earlier version.`
    : '';
  return how + notUsed + uncertain;
}

function KeyPicker({
  matching,
  onPickKey,
}: {
  matching: RowMatching;
  onPickKey: (column: number | null) => Promise<void>;
}): ReactElement {
  const [saving, setSaving] = useState(false);
  const [failure, setFailure] = useState<string | null>(null);
  const chosen = matching.key?.named ? String(matching.key.column) : '';
  // the column chosen stays offered even when it no longer keys the rows, so it can be changed
  const offered: KeyColumn[] = [...matching.keyable];
  if (matching.key?.named && !offered.some((c) => c.column === matching.key?.column))
    offered.push(matching.key);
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
          <option value="">What they hold</option>
          {offered.map((column) => (
            <option key={column.column} value={String(column.column)}>
              {capitalised(columnName(column))}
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
}: {
  sheet: SheetDiff;
  /** keeps the column chosen to key this sheet's rows (null: what they hold); absent where it cannot be kept */
  onPickKey?: (column: number | null) => Promise<void>;
}): ReactElement | null {
  const matching = rowMatchingOf(sheet);
  if (!matching) return null;
  const warn = matching.by === 'position' || matching.uncertain.length > 0 || matching.keyNotUsed;
  const choosable = matching.keyable.length > 0 || matching.key?.named === true;
  return (
    <div className={`row-matching ${warn ? 'warn' : ''}`} role="note">
      <span data-testid="row-matching">{said(matching)}</span>
      {onPickKey && choosable ? <KeyPicker matching={matching} onPickKey={onPickKey} /> : null}
    </div>
  );
}
