import { Link, useParams } from 'react-router-dom';
import { ArrowLeft, GitMerge, Lock } from 'lucide-react';
import { T } from '../../shared/glossary';
import { useApi } from '../api';
import { useCrumbs } from '../App';
import { ErrorBox, Loading, Person, Time, plural } from '../components/ui';
import { ImpactPanel } from '../components/Impact';
import { XlsxDiffView } from '../components/XlsxDiff';
import { DocDiffView } from '../components/DocDiff';

/** "What changed since the IC version": a locked version compared with current Main. */
export function SincePage() {
  const { id, vid } = useParams();
  const { data: file } = useApi<any>(`/files/${id}`);
  const { data, error } = useApi<any>(`/files/${id}/since/${vid}`);
  useCrumbs(file && data ? [
    { label: file.workspace.name, to: `/w/${file.workspace.id}` },
    { label: file.file.name, to: `/f/${id}` },
    { label: `Since ${data.from.tag ?? `version ${data.from.number}`}` },
  ] : null);
  if (error) return <div className="page"><ErrorBox error={error} /></div>;
  if (!data || !file) return <div className="page"><Loading label="Comparing…" /></div>;
  const name = data.from.tag ?? `version ${data.from.number}`;
  return (
    <div className="page wide">
      <div className="ph" style={{ marginBottom: 12 }}>
        <div className="grow">
          <h1 data-testid="since-title">What changed since <span className="lock-tag" style={{ fontSize: 16, verticalAlign: 3 }}><Lock size={13} /> {name}</span></h1>
          <div className="sub">
            <Link to={`/f/${id}`}><ArrowLeft size={13} /> {file.file.name}</Link>·
            <span>{T.main} version {data.from.number}{data.from.locked_at ? <> (locked <Time iso={data.from.locked_at} /> by <Person id={data.from.locked_by} withAvatar={false} />)</> : null} compared with {T.main} now (version {data.to.number})</span>·
            <b>{data.diff.summary}</b>
          </div>
        </div>
      </div>
      <div className="grid-2 mb" style={{ gridTemplateColumns: data.impact ? 'minmax(0,1fr) 380px' : '1fr' }}>
        {data.impact && <ImpactPanel impact={data.impact} title={`Key outputs since ${name}`} />}
        <div className="card" data-testid="since-crs">
          <div className="card-h"><GitMerge size={16} /><h3 className="grow">{plural(data.crs.length, 'change request')} merged since</h3></div>
          <div className="list">
            {data.crs.length === 0 && <div className="empty small">Nothing has been merged since {name}.</div>}
            {data.crs.map((c: any) => (
              <div key={c.id} className="list-item" style={{ alignItems: 'flex-start' }}>
                <span className="tag merged">v{c.version_number}</span>
                <div className="grow small">
                  <Link to={`/cr/${c.id}`} className="bold">#{c.number} {c.title}</Link>
                  <div className="muted mt-sm">by <Person id={c.author_id} withAvatar={false} />, merged <Time iso={c.merged_at} /> by <Person id={c.merged_by} withAvatar={false} /></div>
                </div>
              </div>
            ))}
          </div>
        </div>
      </div>
      {file.file.kind === 'xlsx'
        ? <XlsxDiffView diff={data.diff} before={data.before} after={data.after} />
        : <DocDiffView diff={data.diff} before={data.before} after={data.after} />}
    </div>
  );
}
