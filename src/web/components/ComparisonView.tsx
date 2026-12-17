/**
 * The diff view for a comparison whose response does not say which kind of
 * file it is: a workbook diff has `sheets`, a document's `blocks`, and that
 * picks the workbook or the document view. A document comes with both whole
 * models; a workbook of stored versions comes without them, its sheets drawn
 * from windows of those versions (`versions`).
 */
import type { ReactElement } from 'react';
import type { DocModel, WorkbookModel } from '../../engine/browser';
import type { DocDiff, WorkbookDiff } from '../../shared/api/engine';
import type { KeyOutputPlacement } from '../../shared/api/change-requests';
import { DocDiffView } from './doc-diff/DocDiffView';
import { ErrorState } from './states';
import type { Place } from './xlsx-diff/items';
import { XlsxDiffView } from './xlsx-diff/XlsxDiffView';
import type { ComparedVersions } from './xlsx-diff/useServerTrace';

export function ComparisonView({
  diff,
  before,
  after,
  initialFocus,
  outputs,
  versions,
}: {
  diff: WorkbookDiff | DocDiff;
  /** whole models: always for a document; for a workbook only without `versions` */
  before?: WorkbookModel | DocModel;
  after?: WorkbookModel | DocModel;
  /** for a workbook: a cell to arrive at */
  initialFocus?: Place | null;
  /** for a workbook: where the key outputs are in both versions */
  outputs?: KeyOutputPlacement[] | null;
  /** for a workbook: the stored versions compared, so its sheets are drawn from windows */
  versions?: ComparedVersions;
}): ReactElement {
  const workbooks = before && after && 'sheets' in before && 'sheets' in after;
  if ('sheets' in diff && (versions || workbooks)) {
    return (
      <XlsxDiffView
        diff={diff}
        before={workbooks ? before : undefined}
        after={workbooks ? after : undefined}
        initialFocus={initialFocus}
        outputs={outputs}
        versions={versions}
      />
    );
  }
  if ('blocks' in diff && before && after && 'blocks' in before && 'blocks' in after) {
    return <DocDiffView diff={diff} before={before} after={after} />;
  }
  return <ErrorState error="These versions are not the same kind of file." />;
}
