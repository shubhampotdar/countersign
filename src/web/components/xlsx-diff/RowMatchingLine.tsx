/** The line under a compared sheet's name that says how its rows were matched (R3). */
import type { ReactElement } from 'react';
import type { SheetDiff } from '../../../engine/browser';
import { plural } from '../../format';
import { rowMatchingOf } from './row-matching';

export function RowMatchingLine({ sheet }: { sheet: SheetDiff }): ReactElement | null {
  const matching = rowMatchingOf(sheet);
  if (!matching) return null;
  if (matching.by === 'position') {
    return (
      <div className="row-matching warn" data-testid="row-matching" role="note">
        Some rows were matched by their place on the sheet, not by what they hold: comparing them
        all would take too long. A change listed here may compare two rows that do not belong
        together.
      </div>
    );
  }
  const count = matching.uncertain.length;
  return (
    <div className={`row-matching ${count ? 'warn' : ''}`} data-testid="row-matching" role="note">
      Rows matched by what they hold.
      {count
        ? ` ${plural(count, 'row')} could also be matched another way: they are marked “?” beside their number. Check those changes against the earlier version.`
        : ''}
    </div>
  );
}
