/** One version, or "what changed" between two versions (?compare=<older id>). */
import type { ReactElement } from 'react';
import { Link, useParams, useSearchParams } from 'react-router-dom';
import { ArrowLeft, Download } from 'lucide-react';
import type { DocDiff, WorkbookDiff } from '../../engine/browser';
import type { FilePageData, VersionModel, VersionView } from '../../shared/api-types';
import { T } from '../../shared/glossary';
import { downloadUrl, useApi } from '../api';
import { ComparisonView } from '../components/ComparisonView';
import { ErrorBox, Loading, Person, Time } from '../components/ui';
import { VersionPreview } from '../components/VersionPreview';
import { useCrumbs } from '../crumbs';

function versionTitle(version: VersionView): string {
  return version.draft_id ? `Draft version ${version.number}` : `Version ${version.number}`;
}

export function VersionPage(): ReactElement {
  const { id } = useParams();
  const [params] = useSearchParams();
  const compare = params.get('compare');
  const { data: view, error } = useApi<VersionModel>(`/versions/${id}/view`);
  const { data: file } = useApi<FilePageData>(view ? `/files/${view.version.file_id}` : null);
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
  if (error) {
    return (
      <div className="page">
        <ErrorBox error={error} />
      </div>
    );
  }
  if (!view || !file) {
    return (
      <div className="page">
        <Loading />
      </div>
    );
  }
  const { version } = view;
  let body: ReactElement;
  if (!compare) {
    body = (
      <VersionPreview versionId={version.id} fileId={file.file.id} blame={!version.draft_id} />
    );
  } else if (!diff || !before) {
    body = <Loading label="Comparing…" />;
  } else {
    body = <ComparisonView diff={diff} before={before.model} after={view.model} />;
  }
  return (
    <div className={`page ${compare ? 'wide' : ''}`}>
      <div className="ph" style={{ marginBottom: 12 }}>
        <div className="grow">
          <h1>
            {version.draft_id
              ? `Draft version ${version.number}`
              : `${T.main} version ${version.number}`}
            {compare && before ? (
              <span className="muted" style={{ fontWeight: 400 }}>
                {' '}
                compared with {before.version.draft_id ? 'draft ' : ''}version{' '}
                {before.version.number}
              </span>
            ) : null}
          </h1>
          <div className="sub">
            <Link to={`/f/${file.file.id}`}>
              <ArrowLeft size={13} /> {file.file.name}
            </Link>{' '}
            · {version.message} · <Person id={version.author_id} withAvatar={false} />{' '}
            <Time iso={version.created_at} />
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
