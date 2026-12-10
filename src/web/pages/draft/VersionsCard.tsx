/** The versions added to a draft, newest first, down to the version of Main it started from. */
import type { ReactElement, ReactNode } from 'react';
import { Download, GitBranch } from 'lucide-react';
import type { VersionView } from '../../../shared/api/records';
import { T } from '../../../shared/glossary';
import { downloadUrl } from '../../api/call';
import { Empty } from '../../components/states';
import { Avatar, Time } from '../../components/ui';
import { fmtBytes } from '../../format';
import { useSession } from '../../session';

export function VersionsCard({
  versions,
  base,
  more,
}: {
  versions: VersionView[];
  base: VersionView;
  /** the way to older versions, while there are more than those shown */
  more?: ReactNode;
}): ReactElement {
  const { users } = useSession();
  return (
    <div className="card">
      <div className="card-h">
        <h3>{T.versions} in this draft</h3>
      </div>
      <div className="list">
        {versions.length === 0 ? <Empty small>None yet</Empty> : null}
        {versions.map((v) => (
          <div key={v.id} className="list-item" style={{ alignItems: 'flex-start' }}>
            <Avatar user={users[v.authorId]} size="sm" />
            <div className="grow" style={{ minWidth: 0 }}>
              <div className="small">
                <b>Draft version {v.number}</b>{' '}
                <span className="muted">
                  · {v.source === 'editor' ? 'edited in browser' : 'uploaded'}
                </span>
              </div>
              <div className="small mt-sm">{v.message}</div>
              <div className="tiny muted mt-sm">
                <Time iso={v.createdAt} /> · {fmtBytes(v.size)}
              </div>
              {v.writeMode === 'rebuild' ? (
                <div className="tiny warn-text mt-sm">
                  Saved by rebuilding the file: charts, pivot tables, images or macros may have been
                  lost.
                </div>
              ) : null}
            </div>
            <a className="btn sm ghost" href={downloadUrl(v.id)} title="Download">
              <Download size={13} />
            </a>
          </div>
        ))}
        {more}
        <div className="list-item small muted">
          <GitBranch size={14} /> Started from {T.main} version {base.number}
        </div>
      </div>
    </div>
  );
}
