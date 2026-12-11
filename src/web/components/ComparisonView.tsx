/**
 * The diff view for a comparison whose response does not say which kind of
 * file it is: a workbook diff and models have `sheets`, a document's have
 * `blocks`, and that picks the workbook or the document view.
 */
import type { ReactElement } from 'react';
import type { DocModel, WorkbookModel } from '../../engine/browser';
import type { DocDiff, WorkbookDiff } from '../../shared/api/engine';
import type { KeyOutputPlacement } from '../../shared/api/change-requests';
import { DocDiffView } from './doc-diff/DocDiffView';
import { ErrorState } from './states';
import type { Place } from './xlsx-diff/items';
import { XlsxDiffView } from './xlsx-diff/XlsxDiffView';

export function ComparisonView({
  diff,
  before,
  after,
  initialFocus,
  outputs,
}: {
  diff: WorkbookDiff | DocDiff;
  before: WorkbookModel | DocModel;
  after: WorkbookModel | DocModel;
  /** for a workbook: a cell to arrive at */
  initialFocus?: Place | null;
  /** for a workbook: where the key outputs are in both versions */
  outputs?: KeyOutputPlacement[] | null;
}): ReactElement {
  if ('sheets' in diff && 'sheets' in before && 'sheets' in after) {
    return (
      <XlsxDiffView
        diff={diff}
        before={before}
        after={after}
        initialFocus={initialFocus}
        outputs={outputs}
      />
    );
  }
  if ('blocks' in diff && 'blocks' in before && 'blocks' in after) {
    return <DocDiffView diff={diff} before={before} after={after} />;
  }
  return <ErrorState error="These versions are not the same kind of file." />;
}
