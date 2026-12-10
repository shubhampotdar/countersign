/** One version, or "what changed" between two versions (?compare=<older id>). */
import type { ReactElement } from 'react';
import { Link, useParams, useSearchParams } from 'react-router-dom';
import { ArrowLeft, Download } from 'lucide-react';
import type { DocDiff, WorkbookDiff } from '../../engine/browser';
import type { FilePageData } from '../../shared/api/files';
import type { VersionView } from '../../shared/api/records';
import type { VersionModel } from '../../shared/api/versions';
import { T } from '../../shared/glossary';
import { useApi } from '../api/hooks';
import { downloadUrl } from '../api/client';
import { ComparisonView } from '../components/ComparisonView';
import { Person, Time } from '../components/ui';
import { Loading, PageState, ReloadFailed } from '../components/states';
import { VersionPreview } from '../components/version-preview/VersionPreview';
import { useCrumbs } from '../crumbs';

function versionTitle(version: VersionView): string {
  return version.draftId ? `Draft version ${version.number}` : `Version ${version.number}`;
}

export function VersionPage(): ReactElement {
  const { id } = useParams();
  const [params] = useSearchParams();
  const compare = params.get('compare');
  const { data: view, error, reload } = useApi<VersionModel>(`/versions/${id}/view`);
  const { data: file } = useApi<FilePageData>(view ? `/files/${view.version.fileId}` : null);
  const { data: diff } = useApi<WorkbookDiff | DocDiff>(
    compare ? `/versions/${compare}/compare/${id}` : null,
  );
  const { data: before } = useApi<VersionModel>(compare ? `/versions/${compare}/view` : null);
  useCrumbs(
    file && view
      ? [
          { label: file.workspace.name, to: `/w/${file.workspace.id}` },
          { label: file.file.name, to: `/f/${file.file.id}` },
          { label: versionTitle(view.version) },
        ]
      : null,
  );
  if (!view || !file) return <PageState error={error} onRetry={reload} />;
  const { version } = view;
  let body: ReactElement;
  if (!compare) {
    body = <VersionPreview versionId={version.id} fileId={file.file.id} blame={!version.draftId} />;
  } else if (!diff || !before) {
    body = <Loading label="Comparing…" />;
  } else {
    body = <ComparisonView diff={diff} before={before.model} after={view.model} />;
  }
  return (
    <div className={`page ${compare ? 'wide' : ''}`}>
      <ReloadFailed error={error} onRetry={reload} />
      <div className="ph" style={{ marginBottom: 12 }}>
        <div className="grow">
          <h1>
            {version.draftId
              ? `Draft version ${version.number}`
              : `${T.main} version ${version.number}`}
            {compare && before ? (
              <span className="muted" style={{ fontWeight: 400 }}>
                {' '}
                compared with {before.version.draftId ? 'draft ' : ''}version{' '}
                {before.version.number}
              </span>
            ) : null}
          </h1>
          <div className="sub">
            <Link to={`/f/${file.file.id}`}>
              <ArrowLeft size={13} /> {file.file.name}
            </Link>{' '}
            · {version.message} · <Person id={version.authorId} withAvatar={false} />{' '}
            <Time iso={version.createdAt} />
            {diff ? (
              <>
                {' '}
                · <b>{diff.summary}</b>
              </>
            ) : null}
          </div>
        </div>
        <div className="actions">
          <a className="btn" href={downloadUrl(version.id)}>
            <Download size={15} /> Download
          </a>
        </div>
      </div>
      {body}
    </div>
  );
}
