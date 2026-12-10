/** Adding a version to a draft by uploading a copy edited in Excel or Word. */
import { useState, type ReactElement } from 'react';
import { Upload, Wand2 } from 'lucide-react';
import type { FileKind } from '../../../engine/browser';
import { T } from '../../../shared/glossary';
import { sampleEdit } from '../../../shared/api/demo';
import { uploadDraftVersion } from '../../../shared/api/drafts';
import { call, hrefOf } from '../../api/call';
import type { ApiError } from '../../api/client';
import { useAction } from '../../api/hooks';
import { FileDrop } from '../../components/FileDrop';
import { Notices } from '../../components/Notices';
import { useToast } from '../../toast';

export function UploadCard({
  draftId,
  headVersionId,
  kind,
  onDone,
}: {
  draftId: number;
  /** the draft's newest version on screen: if another arrives first, the server refuses (409) */
  headVersionId: number;
  kind: FileKind;
  onDone: () => void;
}): ReactElement {
  const toast = useToast();
  const [file, setFile] = useState<File | null>(null);
  const [message, setMessage] = useState('');
  /** what reading the last upload could not represent: stays until the next upload */
  const [notices, setNotices] = useState<readonly string[]>([]);
  const { busy, run } = useAction();
  const submit = (chosen: File): Promise<boolean> =>
    run(async () => {
      const form = new FormData();
      form.append('file', chosen);
      form.append('message', message);
      form.append('headVersionId', String(headVersionId));
      setNotices([]);
      const version = await call(uploadDraftVersion, { params: { id: draftId }, form });
      setNotices(version.notices);
      toast('ok', 'New version added to the draft');
      setFile(null);
      setMessage('');
      onDone();
    }, newerArrived);
  // refused as out of date (someone added a version, or the draft closed): the server's words
  // say which; the page loads again to show it, and the chosen file stays to send again
  const newerArrived = (error: ApiError): boolean => {
    if (error.status !== 409) return false;
    toast('error', error.message);
    onDone();
    return true;
  };
  return (
    <div className="card">
      <div className="card-h">
        <Upload size={16} />
        <h3 className="grow">{T.addVersion}</h3>
      </div>
      <div className="card-b col" style={{ gap: 12 }}>
        <Notices notices={notices} />
        <div className="small muted">
          Download the latest version, edit it in {kind === 'xlsx' ? 'Excel' : 'Word'} as usual,
          then upload it here.
        </div>
        <FileDrop
          accept={kind === 'xlsx' ? '.xlsx' : '.docx'}
          inputTestId="upload-input"
          onFiles={(files) => setFile(files[0] ?? null)}
        >
          <Upload size={20} />
          <div className="mt-sm">
            {file ? (
              <b>{file.name}</b>
            ) : (
              <>
                Drop your edited {kind === 'xlsx' ? 'workbook (.xlsx)' : 'document (.docx)'} here,
                or click to choose
              </>
            )}
          </div>
        </FileDrop>
        <label className="field">
          What did you change?
          <input
            className="input"
            value={message}
            onChange={(e) => setMessage(e.target.value)}
            placeholder="e.g. Updated opex to the 2027 budget"
            data-testid="upload-message"
          />
        </label>
        <div className="row">
          <a
            className="small row"
            style={{ gap: 5 }}
            href={hrefOf(sampleEdit, { params: { id: draftId } })}
            title="Demo helper: a copy of the latest version with a few realistic edits, as if edited in Office"
          >
            <Wand2 size={13} /> Demo: download a sample edited copy
          </a>
          <span className="grow" />
          <button
            type="button"
            className="btn primary"
            disabled={!file || busy}
            onClick={() => {
              if (file) void submit(file);
            }}
            data-testid="upload-submit"
          >
            <Upload size={15} /> {busy ? 'Uploading…' : 'Upload version'}
          </button>
        </div>
      </div>
    </div>
  );
}
