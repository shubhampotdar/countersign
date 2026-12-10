/**
 * The later version's cells the engine could not recalculate: their values are the ones Excel
 * stored, which the change may have left out of date. Each is named, and opens in the grid.
 */
import type { ReactElement } from 'react';
import { parseA1 } from '../sheet-grid/addresses';
import type { Place } from './items';

/** "'Rent Roll'!C4" → the sheet and the cell; null when it is not a cell reference. */
export function placeOfReference(reference: string): Place | null {
  const bang = reference.lastIndexOf('!');
  if (bang < 0) return null;
  const quoted = reference.slice(0, bang);
  const sheet = /^'.*'$/.test(quoted) ? quoted.slice(1, -1).replaceAll("''", "'") : quoted;
  const cell = parseA1(reference.slice(bang + 1));
  return cell ? { sheet, ...cell } : null;
}

export function NotRecalculated({
  cells,
  onShow,
}: {
  cells: readonly string[] | undefined;
  /** opens a cell in the grid; absent where there is no grid to show it in */
  onShow?: (place: Place) => void;
}): ReactElement | null {
  if (!cells?.length) return null;
  return (
    <section className="card" aria-labelledby="not-recalculated" data-testid="not-recalculated">
      <div className="card-h">
        <h3 id="not-recalculated" className="grow">
          Not recalculated ({cells.length})
        </h3>
      </div>
      <div className="card-b col" style={{ gap: 8 }}>
        <div className="small muted">
          The app cannot compute these formulas, so they show the value Excel last stored. Open the
          file in Excel to recalculate them before relying on them.
        </div>
        <div className="row" style={{ flexWrap: 'wrap', gap: 6 }}>
          {cells.map((reference) => {
            const place = placeOfReference(reference);
            return place && onShow ? (
              <button
                type="button"
                key={reference}
                className="btn xs mono"
                onClick={() => onShow(place)}
              >
                {reference}
              </button>
            ) : (
              <span key={reference} className="tag mono">
                {reference}
              </span>
            );
          })}
        </div>
      </div>
    </section>
  );
}
