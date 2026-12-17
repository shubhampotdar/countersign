/**
 * One version, or "what changed" between two versions (?compare=<older id>). Each version's details
 * come without its contents; a workbook compared is drawn from windows of the two versions, and
 * only a document's redline fetches both whole documents.
 */
import type { ReactElement } from 'react';
import { KnownPeople } from '../people';
import { Link, useParams, useSearchParams } from 'react-router-dom';
import { ArrowLeft, Download } from 'lucide-react';
import { getFile } from '../../shared/api/files';
import type { VersionView } from '../../shared/api/records';
import { compareVersions, getVersion, viewVersion } from '../../shared/api/versions';
import { T } from '../../shared/glossary';
import { useApi } from '../api/hooks';
import { useRowKeyChoice } from '../components/xlsx-diff/useRowKeyChoice';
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
  const { data: version, error, reload } = useApi(getVersion, id ? { params: { id } } : null);
  const { data: file } = useApi(getFile, version ? { params: { id: version.fileId } } : null);
  const { data: diff, reload: compareAgain } = useApi(
    compareVersions,
    compare && id ? { params: { a: compare, b: id } } : null,
  );
  const { data: before } = useApi(getVersion, compare ? { params: { id: compare } } : null);
  // a document's redline is drawn from the whole documents; a workbook's grid from windows
  const wholeDocs = Boolean(compare) && file?.file.kind === 'docx';
  const { data: afterDoc } = useApi(viewVersion, wholeDocs && id ? { params: { id } } : null);
  const { data: beforeDoc } = useApi(
    viewVersion,
    wholeDocs && compare ? { params: { id: compare } } : null,
  );
  const pickRowKey = useRowKeyChoice(file?.file.id, file?.access, compareAgain);
  useCrumbs(
    file && version
      ? [
          { label: file.workspace.name, to: `/w/${file.workspace.id}` },
          { label: file.file.name, to: `/f/${file.file.id}` },
          { label: versionTitle(version) },
        ]
      : null,
  );
  if (!version || !file) return <PageState error={error} onRetry={reload} />;
  let body: ReactElement;
  if (!compare) {
    body = <VersionPreview versionId={version.id} fileId={file.file.id} blame={!version.draftId} />;
  } else if (!diff || !before || (wholeDocs && (!beforeDoc || !afterDoc))) {
    body = <Loading label="Comparing…" />;
  } else {
    body = (
      <ComparisonView
        diff={diff}
        before={beforeDoc?.model}
        after={afterDoc?.model}
        versions={{ before: before.id, after: version.id }}
        onPickRowKey={pickRowKey}
      />
    );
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
                  compared with {before.draftId ? 'draft ' : ''}version {before.number}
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
