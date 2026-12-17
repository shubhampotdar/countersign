/** Main's versions, newest first: where each came from, what changed, and locking one by name. */
import type { ReactElement } from 'react';
import { Link } from 'react-router-dom';
import { Download, Eye, GitCompare, GitMerge, History, Lock } from 'lucide-react';
import type { FileHistoryVersion, FilePageData } from '../../../shared/api/files';
import type { VersionView } from '../../../shared/api/records';
import { KindChips } from '../../components/Kinds';
import { Person, Time } from '../../components/ui';
import { VersionDownload } from '../../components/DownloadButton';
import { VersionTag } from './VersionTag';

export function HistoryTab({
  data,
  versions,
  onLock,
}: {
  data: FilePageData;
  /** the versions loaded so far, newest first: the page's first ones and any shown after */
  versions: readonly FileHistoryVersion[];
  /** absent when this person may not lock versions */
  onLock?: (version: VersionView) => void;
}): ReactElement {
  return (
    <div className="card">
      <div className="list">
        {versions.map((version, index) => (
          <HistoryRow
            key={version.id}
            data={data}
            version={version}
            // versions are newest first, so the one before this is next in the list
            previous={versions[index + 1]}
            isCurrent={index === 0}
            onLock={onLock}
          />
        ))}
      </div>
    </div>
  );
}

function HistoryRow({
  data,
  version,
  previous,
  isCurrent,
  onLock,
}: {
  data: FilePageData;
  version: FileHistoryVersion;
  previous: FileHistoryVersion | undefined;
  isCurrent: boolean;
  /** absent when this person may not lock versions */
  onLock?: (version: VersionView) => void;
}): ReactElement {
  const merged = version.source === 'merge';
  const counts = version.changes?.counts;
  return (
    <div className="list-item" data-testid="version-row">
      <span className={`tl-icon ${merged ? 'merged' : 'brand'}`} style={{ border: 0 }}>
        {merged ? <GitMerge size={15} /> : <History size={15} />}
      </span>
      <div className="grow" style={{ minWidth: 0 }}>
        <div className="row" style={{ gap: 8 }}>
          <b>Version {version.number}</b>
          {isCurrent ? <span className="tag main">current</span> : null}
          <VersionTag version={version} />
        </div>
        <div className="small mt-sm">
          {version.cr ? (
            <>
              From{' '}
              <Link to={`/cr/${version.cr.id}`}>
                #{version.cr.number} {version.cr.title}
              </Link>{' '}
              (by <Person id={version.cr.authorId} withAvatar={false} />)
            </>
          ) : (
            version.message
          )}
        </div>
        <div className="small muted mt-sm">
          {merged ? 'Merged' : 'Added'} by <Person id={version.authorId} withAvatar={false} /> ·{' '}
          <Time iso={version.createdAt} />
        </div>
        {counts ? (
          <div className="mt-sm">
            <KindChips kind={data.file.kind} counts={counts} compact testId="version-kinds" />
          </div>
        ) : null}
        {/* why there are no counts (it could not be compared, not that nothing changed), or that
            those shown are from before the comparison changed (`earlier`) */}
        {version.changes?.refusal ? (
          <div className="small muted mt-sm" data-testid="version-refused">
            {version.changes.refusal.message}
          </div>
        ) : null}
      </div>
      <div className="row" style={{ gap: 6 }}>
        {previous ? (
          <Link className="btn sm" to={`/v/${version.id}?compare=${previous.id}`}>
            <GitCompare size={13} /> What changed
          </Link>
        ) : null}
        <Link className="btn sm" to={`/v/${version.id}`}>
          <Eye size={13} /> View
        </Link>
        <VersionDownload
          version={version}
          fileName={data.file.name}
          className="btn sm"
          icon={<Download size={13} />}
        />
        <LockAction fileId={data.file.id} version={version} isCurrent={isCurrent} onLock={onLock} />
      </div>
    </div>
  );
}

/** A locked version links to "since then" (except the current one, where nothing has changed since); others can be locked. */
function LockAction({
  fileId,
  version,
  isCurrent,
  onLock,
}: {
  fileId: number;
  version: VersionView;
  isCurrent: boolean;
  /** absent when this person may not lock versions */
  onLock?: (version: VersionView) => void;
}): ReactElement | null {
  if (!version.locked) {
    if (!onLock) return null;
    return (
      <button
        type="button"
        className="btn sm ghost"
        onClick={() => onLock(version)}
        title="Name and lock this version"
        data-testid={`lock-${version.number}`}
      >
        <Lock size={13} />
      </button>
    );
  }
  if (isCurrent) return null;
  return (
    <Link className="btn sm" to={`/f/${fileId}/since/${version.id}`}>
      Since then
    </Link>
  );
}
