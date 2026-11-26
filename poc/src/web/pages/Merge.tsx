import { useEffect, useState } from 'react';
import { Link, useNavigate, useParams } from 'react-router-dom';
import { AlertTriangle, ArrowLeft, Check, CheckCircle2, GitMerge, Grid3x3, Pilcrow, Info } from 'lucide-react';
import { T } from '../../shared/glossary';
import { api, useApi } from '../api';
import { useCrumbs } from '../App';
import { ErrorBox, Loading, plural, useToast } from '../components/ui';
import { Segs } from '../components/DocDiff';
import { ImpactPanel } from '../components/Impact';
import { InteractionNotice } from '../components/Interactions';

interface Version { exists: boolean; text: string; formula?: string; address?: string; detail?: string }
interface Conflict {
  id: string; kind: string; sheet: string; location: string; label?: string; description: string;
  base?: Version; main?: Version; branch?: Version; options: { key: string; label: string }[]; allowCustom: boolean; resolution?: string;
}

const KIND_TITLE: Record<string, string> = {
  cell: 'Both sides changed this cell',
  'row-delete-edit': 'Row deleted on one side, edited on the other',
  'col-delete-edit': 'Column deleted on one side, edited on the other',
  'sheet-delete-edit': 'Sheet deleted on one side, edited on the other',
  'sheet-rename': 'Sheet renamed differently on both sides',
  'sheet-add-add': 'Both sides added a sheet with the same name',
  paragraph: 'Both sides changed this paragraph',
  'paragraph-delete-edit': 'Paragraph deleted on one side, edited on the other',
};

export function MergePage() {
  const { id } = useParams();
  const nav = useNavigate();
  const toast = useToast();
  const { data: cr, error } = useApi<any>(`/change-requests/${id}`);
  const [res, setRes] = useState<Record<string, string>>({});
  const [custom, setCustom] = useState<Record<string, string>>({});
  const [preview, setPreview] = useState<any>(null);
  const [busy, setBusy] = useState(false);
  useCrumbs(cr ? [
    { label: cr.workspace.name, to: `/w/${cr.workspace.id}` },
    { label: `${T.changeRequest} #${cr.cr.number}`, to: `/cr/${cr.cr.id}` },
    { label: 'Resolve conflicts' },
  ] : null);

  useEffect(() => {
    let live = true;
    api(`/change-requests/${id}/merge-preview`, { body: { resolutions: res } }).then((p) => { if (live) setPreview(p); }).catch((e) => toast('error', e.message));
    return () => { live = false; };
  // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [id, JSON.stringify(res)]);

  if (error) return <div className="page"><ErrorBox error={error} /></div>;
  if (!cr || !preview) return <div className="page"><Loading label="Combining changes…" /></div>;
  const conflicts: Conflict[] = preview.conflicts;
  const decided = conflicts.filter((c) => res[c.id] !== undefined && (!res[c.id].startsWith('custom:') || res[c.id].length > 7)).length;
  const otherBlockers = (preview.blockers as string[]).filter((b) => !/conflict/i.test(b));
  const isDoc = cr.file.kind === 'docx';

  const choose = (cid: string, v: string) => setRes((r) => ({ ...r, [cid]: v }));
  const merge = async () => {
    setBusy(true);
    try {
      const v = await api(`/change-requests/${id}/merge`, { body: { resolutions: res } });
      toast('ok', `Merged into ${T.main} as version ${v.number}`);
      nav(`/cr/${id}`);
    } catch (e) { toast('error', (e as Error).message); setBusy(false); }
  };

  if (cr.cr.status !== 'open') {
    return <div className="page"><div className="banner info"><Info size={16} /> This change request is {cr.cr.status}. <Link to={`/cr/${id}`}>Back</Link></div></div>;
  }
  return (
    <div className="page" style={{ maxWidth: 1100 }}>
      <div className="ph">
        <div className="grow">
          <h1>Resolve conflicts</h1>
          <div className="sub">
            <Link to={`/cr/${id}`}><ArrowLeft size={13} /> #{cr.cr.number} {cr.cr.title}</Link>
          </div>
        </div>
      </div>
      <div className="banner info mb">
        <Info size={16} />
        <div>
          {T.main} changed after this draft started. Everything that does not clash has been combined automatically
          {preview.stats && Object.keys(preview.stats).length > 0 && (isDoc
            ? ` (${plural(preview.stats.fromMain ?? 0, 'paragraph')} from ${T.main}, ${plural(preview.stats.fromBranch ?? 0, 'paragraph')} from the draft)`
            : ` (${plural(preview.stats.fromMain ?? 0, 'cell')} from ${T.main}, ${plural(preview.stats.fromBranch ?? 0, 'cell')} from the draft${preview.stats.rowsInserted ? `, ${plural(preview.stats.rowsInserted, 'row')} inserted` : ''})`)}.
          {' '}For each item below, choose which version to keep, or type the final value.
        </div>
      </div>
      {preview.impact && (
        <div className="mb">
          <ImpactPanel impact={preview.impact} rule={preview.rule} title={decided === conflicts.length ? 'Outputs after merging with these decisions' : 'What this does to the outputs'} testId="merge-impact" />
        </div>
      )}
      <InteractionNotice data={preview.interactions} />
      {preview.writer?.writer === 'rebuild' && <div className="notice mb" data-testid="rebuild-notice"><AlertTriangle size={16} /> <div><b>The merged file will be rebuilt, not patched.</b> {preview.writer.notices.join(' ')}</div></div>}
      {conflicts.length === 0 && <div className="banner ok mb"><CheckCircle2 size={16} /> No conflicts: this can be merged directly.</div>}
      {conflicts.map((c, i) => (
        <ConflictCard
          key={c.id} c={c} n={i + 1} choice={res[c.id]} customText={custom[c.id] ?? ''}
          onChoose={(v) => choose(c.id, v)}
          onCustom={(t) => { setCustom((x) => ({ ...x, [c.id]: t })); choose(c.id, `custom:${t}`); }}
        />
      ))}
      <div className="card" style={{ position: 'sticky', bottom: 12, boxShadow: 'var(--shadow-lg)' }}>
        <div className="card-b row">
          {decided === conflicts.length ? <CheckCircle2 size={18} color="var(--ok)" /> : <AlertTriangle size={18} color="#d4a72c" />}
          <b data-testid="decided-count">{decided} of {conflicts.length} decided</b>
          <span className="grow small muted">{otherBlockers.length ? otherBlockers.join(' ') : decided === conflicts.length ? `Merging creates a new version of ${T.main} and closes the request.` : ''}</span>
          <button className="btn merge lg" disabled={busy || decided < conflicts.length || otherBlockers.length > 0} onClick={merge} data-testid="complete-merge">
            <GitMerge size={16} /> {busy ? 'Merging…' : `Complete merge`}
          </button>
        </div>
      </div>
    </div>
  );
}

function ConflictCard({ c, n, choice, customText, onChoose, onCustom }: {
  c: Conflict; n: number; choice?: string; customText: string; onChoose: (v: string) => void; onCustom: (t: string) => void;
}) {
  const isPara = c.kind.startsWith('paragraph');
  const isDangling = c.id.startsWith('ref|');
  const threeWay = (c.kind === 'cell' && !isDangling) || c.kind === 'paragraph' || c.kind === 'sheet-rename';
  const boxes: Array<{ key: string; who: string; v?: Version }> = [
    { key: 'base', who: 'Starting point', v: c.base },
    { key: 'main', who: `${T.main} (now)`, v: c.main },
    { key: 'branch', who: 'This draft', v: c.branch },
  ];
  const isCustom = choice?.startsWith('custom:');
  return (
    <div className={`card conflict ${choice ? 'decided' : ''}`} data-testid="conflict">
      <div className="card-h">
        <span className="tag warn">{n}</span>
        {isPara ? <Pilcrow size={15} /> : <Grid3x3 size={15} />}
        <div className="grow">
          <b>{isDangling ? 'Formula points at something the other side deleted' : KIND_TITLE[c.kind] ?? c.kind}</b>
          <div className="small muted">{c.sheet === 'Document' ? c.location : /^[A-Z]+\d+$/.test(c.location) ? `${c.sheet}!${c.location}` : `${c.sheet} · ${c.location}`}{c.label ? ` · ${c.label}` : ''}</div>
        </div>
        {choice && <span className="tag ok"><Check size={11} /> decided</span>}
      </div>
      <div className="card-b col" style={{ gap: 12 }}>
        <div className="small">{c.description}</div>
        <div className="cf-grid" style={isPara ? { gridTemplateColumns: '1fr' } : undefined}>
          {boxes.map((b) => {
            const selectable = threeWay && b.v?.exists !== undefined;
            const segs = b.v?.detail ? safeParse(b.v.detail) : null;
            return (
              <button
                key={b.key} type="button"
                className={`cf-opt ${selectable ? '' : 'disabled'} ${choice === b.key ? 'chosen' : ''}`}
                onClick={() => selectable && onChoose(b.key)}
                data-testid={`choose-${b.key}`}
              >
                <span className="who"><span>{b.who}{b.v?.address && !isPara ? ` · ${b.v.address}` : ''}</span>{choice === b.key && <Check size={14} />}</span>
                {isPara ? (
                  <span className="t">{segs ? <Segs segs={segs} /> : b.v?.text}</span>
                ) : (
                  <>
                    <span className="v">{b.v?.text ?? '—'}</span>
                    {b.v?.formula && <span className="f">{b.v.formula}</span>}
                  </>
                )}
              </button>
            );
          })}
        </div>
        {!threeWay && (
          <div className="row" style={{ flexWrap: 'wrap' }}>
            {c.options.map((o) => (
              <button key={o.key} className={`btn ${choice === o.key ? 'primary' : ''}`} onClick={() => onChoose(o.key)} data-testid={`option-${o.key}`}>
                {choice === o.key && <Check size={14} />} {o.label}
              </button>
            ))}
          </div>
        )}
        {c.allowCustom && (
          <div className={`row ${isCustom ? '' : ''}`} style={{ alignItems: isPara ? 'flex-start' : 'center' }}>
            <span className="small muted nowrap">Or type the final {isPara ? 'wording' : 'value'}:</span>
            {isPara ? (
              <textarea className="textarea" style={isCustom ? { borderColor: 'var(--brand-2)' } : undefined} value={customText} placeholder={c.main?.text} onFocus={() => { if (!customText && c.main?.text) onCustom(c.main.text); }} onChange={(e) => onCustom(e.target.value)} data-testid="custom-input" />
            ) : (
              <input className="input" style={{ maxWidth: 320, ...(isCustom ? { borderColor: 'var(--brand-2)' } : {}) }} value={customText} placeholder="e.g. 6.15% or =B5*B11" onChange={(e) => onCustom(e.target.value)} data-testid="custom-input" />
            )}
          </div>
        )}
      </div>
    </div>
  );
}

function safeParse(s: string) { try { return JSON.parse(s); } catch { return null; } }
