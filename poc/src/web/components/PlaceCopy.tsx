import { useRef, useState } from 'react';
import { useNavigate } from 'react-router-dom';
import { FileInput, Fingerprint, GitBranch, Search, Upload } from 'lucide-react';
import { T } from '../../shared/glossary';
import { api } from '../api';
import { Modal, absTime, useToast } from './ui';

/**
 * "This copy was downloaded from Main version 3 on 14 Nov": recognise a copy
 * that went out and came back, and turn it into a draft against exactly that version.
 */
export function PlaceCopyModal({ fileId, kind, onClose }: { fileId: number; kind: 'xlsx' | 'docx'; onClose: () => void }) {
  const nav = useNavigate();
  const toast = useToast();
  const input = useRef<HTMLInputElement>(null);
  const [file, setFile] = useState<File | null>(null);
  const [res, setRes] = useState<any>(null);
  const [busy, setBusy] = useState(false);
  const [name, setName] = useState('');
  const [message, setMessage] = useState('');
  const examine = async (f: File) => {
    setFile(f); setBusy(true); setRes(null);
    const form = new FormData();
    form.append('file', f);
    try {
      const r = await api(`/files/${fileId}/place`, { form });
      setRes(r);
      setName(`Returned copy: ${f.name.replace(/\.(xlsx|docx)$/i, '')}`);
    } catch (e) { toast('error', (e as Error).message); setFile(null); } finally { setBusy(false); }
  };
  const open = async () => {
    setBusy(true);
    try {
      const out = await api(`/files/${fileId}/place/draft`, { body: { token: res.token, versionId: res.version.id, name, message, originalName: file!.name } });
      toast('ok', `Opened as draft “${out.draft.name}”`);
      nav(`/d/${out.draft.id}`);
    } catch (e) { toast('error', (e as Error).message); setBusy(false); }
  };
  const v = res?.version;
  return (
    <Modal title="Upload a returned copy" onClose={onClose} width={640} footer={res && !res.unchanged ? (
      <>
        <button className="btn" onClick={onClose}>Cancel</button>
        <button className="btn primary" disabled={busy} onClick={open} data-testid="place-open">
          <GitBranch size={15} /> {res.suggestion === 'add-to-draft' ? `Add as a new version of “${res.draft.name}”` : `Open as a new draft from ${v.draft_id ? 'its starting point' : `version ${v.number}`}`}
        </button>
      </>
    ) : undefined}>
      {!res && (
        <>
          <div className="small muted">A copy that went out (by email, to a lender, to the other side’s counsel) and came back edited. {T.main} is not touched: the copy becomes a draft against exactly the version that was sent, so you can review it and merge it like any other change.</div>
          <div className="dropzone" onClick={() => input.current?.click()} onDragOver={(e) => e.preventDefault()} onDrop={(e) => { e.preventDefault(); const f = e.dataTransfer.files?.[0]; if (f) void examine(f); }}>
            <Upload size={20} />
            <div className="mt-sm">{busy ? 'Reading the file…' : file ? file.name : `Drop the returned ${kind === 'xlsx' ? 'workbook' : 'document'} here, or click to choose`}</div>
            <input ref={input} type="file" accept={kind === 'xlsx' ? '.xlsx' : '.docx'} hidden onChange={(e) => { const f = e.target.files?.[0]; if (f) void examine(f); }} data-testid="place-input" />
          </div>
        </>
      )}
      {res && (
        <div className="col" style={{ gap: 12 }} data-testid="place-result">
          {res.how === 'stamp' ? (
            <div className="verified"><Fingerprint size={18} style={{ flex: 'none' }} /><div>
              <b>This copy was downloaded from {v.label}</b>{res.stamp.downloadedAt ? <> on {absTime(res.stamp.downloadedAt)}</> : null}{res.stamp.downloadedBy ? <> by {res.stamp.downloadedBy}</> : null}.
              <div className="small mt-sm">Recognised from the version stamp inside the file, so the comparison is against exactly what was sent.</div>
            </div></div>
          ) : (
            <div className="notice"><Search size={18} style={{ flex: 'none' }} /><div>
              <b>No version stamp in this file. Best guess: it is based on {v.label}</b> ({Math.round(res.similarity * 100)}% of its {kind === 'xlsx' ? 'cells' : 'paragraphs'} match).
              <div className="small mt-sm">{res.foreignStamp ? `It carries a stamp from another file (“${res.foreignStamp.fileName}”), so it was matched by content instead. ` : ''}This is a guess from the content; check the changes before asking for review.</div>
            </div></div>
          )}
          <div className="valbox">
            <div className="tiny muted bold">COMPARED WITH {v.label.toUpperCase()}</div>
            <div className="v" data-testid="place-summary">{res.summary}</div>
            {!res.isCurrentMain && <div className="small muted mt-sm">{T.main} has moved on since (now version {res.mainNumber}); when the draft is merged, both sets of changes are combined and any clash is shown for a decision.</div>}
          </div>
          {res.unchanged ? <div className="small muted">The copy is identical in content to that version; there is nothing to review.</div> : res.suggestion !== 'add-to-draft' && (
            <>
              <label className="field">Draft name<input className="input" value={name} onChange={(e) => setName(e.target.value)} data-testid="place-name" /></label>
              <label className="field">Note<input className="input" value={message} onChange={(e) => setMessage(e.target.value)} placeholder="e.g. Tenant’s counsel comments, received 24 Nov" data-testid="place-message" /></label>
            </>
          )}
          {res.suggestion === 'new-draft-from-base' && <div className="small muted"><FileInput size={13} /> It came from a draft that is no longer active, so the new draft starts from that draft’s starting point.</div>}
        </div>
      )}
    </Modal>
  );
}
