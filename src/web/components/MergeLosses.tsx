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
  /** how many there are in all, when the server sent only the first of them */
  total?: number;
  testId: string;
}): ReactElement | null {
  if (!items?.length) return null;
  const more = total === undefined ? 0 : total - items.length;
  return (
    <div className="small" data-testid={testId}>
      <b>{title}</b>
      <ul className="ev-list">
        {items.map((item) => (
          <li key={item}>{item}</li>
        ))}
        {more > 0 ? <li className="muted">and {more} more</li> : null}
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
  /** how many `notCarried` holds in all: the server sends at most the first fifty */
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
