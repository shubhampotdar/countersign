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
  testId,
}: {
  title: string;
  items: readonly string[] | null | undefined;
  testId: string;
}): ReactElement | null {
  if (!items?.length) return null;
  return (
    <div className="small" data-testid={testId}>
      <b>{title}</b>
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
  merged = true,
}: {
  lost?: readonly string[] | null;
  notCarried?: readonly string[] | null;
  /** false before merging: what the merge would not carry */
  merged?: boolean;
}): ReactElement | null {
  if (!lost?.length && !notCarried?.length) return null;
  return (
    <div className="col" style={{ gap: 6 }}>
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
        testId="merge-not-carried"
      />
    </div>
  );
}
