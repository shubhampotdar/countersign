import { Link, useParams, useSearchParams } from 'react-router-dom';
import { ArrowLeft, Download } from 'lucide-react';
import { T } from '../../shared/glossary';
import { downloadUrl, useApi } from '../api';
import { useCrumbs } from '../App';
import { ErrorBox, Loading, Person, Time } from '../components/ui';
import { VersionPreview } from '../components/VersionPreview';
import { XlsxDiffView } from '../components/XlsxDiff';
import { DocDiffView } from '../components/DocDiff';

/** One version, or "what changed" between two versions (?compare=<older id>). */
export function VersionPage() {
  const { id } = useParams();
  const [params] = useSearchParams();
  const compare = params.get('compare');
  const { data: v, error } = useApi<any>(`/versions/${id}/view`, [id]);
  const { data: file } = useApi<any>(v ? `/files/${v.version.file_id}` : null, [v?.version?.id]);
  const { data: diff } = useApi<any>(compare ? `/versions/${compare}/compare/${id}` : null, [compare, id]);
  const { data: before } = useApi<any>(compare ? `/versions/${compare}/view` : null, [compare]);
  useCrumbs(file ? [
    { label: file.workspace.name, to: `/w/${file.workspace.id}` },
    { label: file.file.name, to: `/f/${file.file.id}` },
    { label: v.version.draft_id ? `Draft version ${v.version.number}` : `Version ${v.version.number}` },
  ] : null);
  if (error) return <div className="page"><ErrorBox error={error} /></div>;
  if (!v || !file) return <div className="page"><Loading /></div>;
  const ver = v.version;
  return (
    <div className={`page ${compare ? 'wide' : ''}`}>
      <div className="ph" style={{ marginBottom: 12 }}>
        <div className="grow">
          <h1>{ver.draft_id ? `Draft version ${ver.number}` : `${T.main} version ${ver.number}`}{compare && before ? <span className="muted" style={{ fontWeight: 400 }}> compared with {before.version.draft_id ? 'draft ' : ''}version {before.version.number}</span> : null}</h1>
          <div className="sub"><Link to={`/f/${file.file.id}`}><ArrowLeft size={13} /> {file.file.name}</Link> · {ver.message} · <Person id={ver.author_id} withAvatar={false} /> <Time iso={ver.created_at} />{diff ? <> · <b>{diff.summary}</b></> : null}</div>
        </div>
        <div className="actions"><a className="btn" href={downloadUrl(ver.id)}><Download size={15} /> Download</a></div>
      </div>
      {compare
        ? (!diff || !before ? <Loading label="Comparing…" /> : v.kind === 'xlsx'
          ? <XlsxDiffView diff={diff} before={before.model} after={v.model} />
          : <DocDiffView diff={diff} before={before.model} after={v.model} />)
        : <VersionPreview versionId={ver.id} fileId={file.file.id} blame={!ver.draft_id} />}
    </div>
  );
}

