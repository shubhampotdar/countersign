/**
 * What a merge did not carry, said the same way wherever the merge is (the merge box, the
 * evidence pack, the merge page before merging): the parts the merged file does not hold, and
 * what a side changed that the merged file does not have. Neither blocks a merge; both are what a
 * reviewer needs to know about it. Nothing is drawn for an empty or missing list.
 */
import type { ReactElement } from 'react';

function Listed({
  title,
  items,
  total,
  testId,
}: {
  title: string;
  items: readonly string[] | null | undefined;
  /**
   * how many separate things there are in all (the engine's count, not the entries: one entry can
   * name several things on a sheet), said as a total and never as "N more"
   */
  total?: number;
  testId: string;
}): ReactElement | null {
  if (!items?.length) return null;
  const listed =
    items.length === 1 ? 'the first is listed' : `the first ${items.length} are listed`;
  return (
    <div className="small" data-testid={testId}>
      <b>{title}</b>
      {total !== undefined && total > items.length ? (
        <div className="muted">
          {total} things in all; {listed}.
        </div>
      ) : null}
      <ul className="ev-list">
        {items.map((item) => (
          <li key={item}>{item}</li>
        ))}
      </ul>
    </div>
  );
}

export function MergeLosses({
  lost,
  notCarried,
  notCarriedCount,
  merged = true,
}: {
  lost?: readonly string[] | null;
  notCarried?: readonly string[] | null;
  /** how many things `notCarried` names in all (the engine's total): the server sends at most the first fifty entries */
  notCarriedCount?: number;
  /** false before merging: what the merge would not carry */
  merged?: boolean;
}): ReactElement | null {
  if (!lost?.length && !notCarried?.length) return null;
  return (
    <div className="col merge-losses">
      <Listed
        title={merged ? 'Not in the merged file:' : 'The merged file would not hold:'}
        items={lost}
        testId="merge-lost"
      />
      <Listed
        title={
          merged
            ? 'Not carried into the merged file (found when it was read back):'
            : 'Would not be carried into the merged file:'
        }
        items={notCarried}
        total={notCarriedCount}
        testId="merge-not-carried"
      />
    </div>
  );
}
