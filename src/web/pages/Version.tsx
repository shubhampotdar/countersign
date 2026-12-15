/** One version, or "what changed" between two versions (?compare=<older id>). */
import type { ReactElement } from 'react';
import { KnownPeople } from '../people';
import { Link, useParams, useSearchParams } from 'react-router-dom';
import { ArrowLeft, Download } from 'lucide-react';
import { getFile } from '../../shared/api/files';
import type { VersionView } from '../../shared/api/records';
import { compareVersions, viewVersion } from '../../shared/api/versions';
import { T } from '../../shared/glossary';
import { useApi } from '../api/hooks';
import { Notices } from '../components/Notices';
import { ComparisonView } from '../components/ComparisonView';
import { Person, Time } from '../components/ui';
import { Loading, PageState, ReloadFailed } from '../components/states';
import { VersionPreview } from '../components/version-preview/VersionPreview';
import { VersionDownload } from '../components/DownloadButton';
import { useCrumbs } from '../crumbs';

function versionTitle(version: VersionView): string {
  return version.draftId ? `Draft version ${version.number}` : `Version ${version.number}`;
}

export function VersionPage(): ReactElement {
  const { id } = useParams();
  const [params] = useSearchParams();
  const compare = params.get('compare');
  const { data: view, error, reload } = useApi(viewVersion, id ? { params: { id } } : null);
  const { data: file } = useApi(getFile, view ? { params: { id: view.version.fileId } } : null);
  const { data: diff } = useApi(
    compareVersions,
    compare && id ? { params: { a: compare, b: id } } : null,
  );
  const { data: before } = useApi(viewVersion, compare ? { params: { id: compare } } : null);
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
    // the people this page's answer names, for every name shown on it
    <KnownPeople users={file.users}>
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
            <VersionDownload
              version={version}
              fileName={file.file.name}
              icon={<Download size={15} />}
              words="Download"
            />
          </div>
        </div>
        {/* a comparison's own notices already include its versions' */}
        {compare ? null : <Notices notices={version.notices} className="mb" />}
        {body}
      </div>
    </KnownPeople>
  );
}
