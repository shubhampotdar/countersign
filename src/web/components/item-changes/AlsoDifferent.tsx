/**
 * What the comparison found different but lists no item for (column widths, merged cells, the
 * date system, parts beyond the cells, tracked changes a document arrived with), in the engine's
 * words. Shown so that a comparison with every count at 0 is never taken for "no changes".
 */
import type { ReactElement } from 'react';

export function AlsoDifferent({
  items,
}: {
  items: readonly string[] | undefined;
}): ReactElement | null {
  if (!items?.length) return null;
  return (
    <section className="card" aria-labelledby="also-different-h" data-testid="also-different">
      <div className="card-h">
        <h3 id="also-different-h" className="grow">
          Also different ({items.length})
        </h3>
      </div>
      <ul className="list small">
        {items.map((item) => (
          <li key={item}>{item}</li>
        ))}
      </ul>
    </section>
  );
}

/** Whether a diff lists anything beyond the changes stepped through: items, or what is also different. */
export function listsMore(
  sections: readonly unknown[],
  others: readonly unknown[],
  alsoDifferent: readonly string[] | undefined,
): boolean {
  return sections.length > 0 || others.length > 0 || (alsoDifferent?.length ?? 0) > 0;
}
