/** What a draft changes: the summary against its starting point, and a closed request's outcome. */
import type { ReactElement } from 'react';
import { Link } from 'react-router-dom';
import { GitCompare, Info } from 'lucide-react';
import type { DraftPageData } from '../../../shared/api/drafts';
import type { ChangeRequestRecord } from '../../../shared/api/records';
import { T } from '../../../shared/glossary';
import { KindChips } from '../../components/Kinds';

export function ClosedRequestBanner({ cr }: { cr: ChangeRequestRecord }): ReactElement {
  return (
    <div className="banner info mb">
      <Info size={16} />
      <div>
        This draft’s {T.changeRequest.toLowerCase()} <Link to={`/cr/${cr.id}`}>#{cr.number}</Link>{' '}
        is <b>{cr.status}</b>.
      </div>
    </div>
  );
}

export function ChangesCard({
  data,
  hasChanges,
}: {
  data: DraftPageData;
  hasChanges: boolean;
}): ReactElement {
  return (
    <div className="card">
      <div className="card-h">
        <h3 className="grow">Changes in this draft</h3>
        {hasChanges ? (
          <Link className="btn sm" to={`/v/${data.head.id}?compare=${data.base.id}`}>
            <GitCompare size={13} /> Compare with starting point
          </Link>
        ) : null}
      </div>
      <div className="card-b">
        {hasChanges ? (
          <div className="bold" data-testid="draft-summary">
            {data.summary}
          </div>
        ) : (
          <div className="muted">No changes yet. Upload an edited file or edit in the browser.</div>
        )}
        {hasChanges && data.counts ? (
          <div className="mt-sm">
            <KindChips kind={data.file.kind} counts={data.counts} compact testId="draft-kinds" />
          </div>
        ) : null}
        <div className="small muted mt-sm">
          Compared with {T.main} version {data.base.number}, the {T.startingPoint} of this draft.
        </div>
      </div>
    </div>
  );
}
