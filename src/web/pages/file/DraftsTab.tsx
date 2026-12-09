/** Every draft of a file, with where it started and its change request. */
import type { ReactElement } from 'react';
import { Link } from 'react-router-dom';
import { GitBranch } from 'lucide-react';
import type { FileDraft } from '../../../shared/api/files';
import type { DraftRecord } from '../../../shared/api/records';
import { T } from '../../../shared/glossary';
import { Empty } from '../../components/states';
import { Person, StatusPill, Time } from '../../components/ui';
import { plural } from '../../format';

function draftState(draft: DraftRecord): string {
  return draft.status === 'active' ? 'not in review yet' : draft.status;
}

export function DraftsTab({ drafts }: { drafts: FileDraft[] }): ReactElement {
  return (
    <div className="card">
      <div className="list">
        {drafts.length === 0 ? <Empty>No drafts yet.</Empty> : null}
        {drafts.map((draft) => (
          <div key={draft.id} className="list-item">
            <GitBranch size={18} color="var(--muted)" />
            <div className="grow">
              <Link to={`/d/${draft.id}`} className="bold">
                {draft.name}
              </Link>
              <div className="small muted mt-sm">
                started by <Person id={draft.createdBy} withAvatar={false} />{' '}
                <Time iso={draft.createdAt} /> from {T.main} version {draft.base.number} ·{' '}
                {plural(draft.versions, 'draft version')}
              </div>
            </div>
            {draft.cr ? (
              <Link to={`/cr/${draft.cr.id}`} className="row small" style={{ gap: 6 }}>
                <StatusPill status={draft.cr.status} /> #{draft.cr.number}
              </Link>
            ) : (
              <span className="tag">{draftState(draft)}</span>
            )}
          </div>
        ))}
      </div>
    </div>
  );
}
