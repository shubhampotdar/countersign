/** Adding a workbook or document to a workspace; it becomes version 1 of Main. */
import { useState, type ReactElement } from 'react';
import { Link } from 'react-router-dom';
import { Upload } from 'lucide-react';
import { T } from '../../../shared/glossary';
import { addFile } from '../../../shared/api/workspaces';
import { call } from '../../api/call';
import { useAction } from '../../api/hooks';
import { FileDrop } from '../../components/FileDrop';
import { Modal } from '../../components/Modal';
import { Notices } from '../../components/Notices';
import { useSession } from '../../session';
import { useToast } from '../../toast';

export function AddFileModal({
  workspaceId,
  onClose,
  onDone,
}: {
  workspaceId: number;
  onClose: () => void;
  onDone: () => void;
}): ReactElement {
  const toast = useToast();
  const { refreshBoot } = useSession();
  const [file, setFile] = useState<File | null>(null);
  /** the file added, kept on screen when reading it could not represent everything */
  const [added, setAdded] = useState<{ id: number; notices: string[] } | null>(null);
  const { busy, failure, run, stillWorking, onStillWorking } = useAction({ inDialog: true });
  const submit = (chosen: File): Promise<boolean> =>
    run(async () => {
      const form = new FormData();
      form.append('file', chosen);
      form.append('message', 'First version');
      const record = await call(addFile, { params: { id: workspaceId }, form, onStillWorking });
      toast('ok', `${chosen.name} added to ${T.main}`);
      refreshBoot();
      // what reading it could not represent is read here, before anyone works on the file
      if (record.notices.length) setAdded({ id: record.id, notices: record.notices });
      else onDone();
    });
  if (added) {
    return (
      <Modal
        title="File added"
        onClose={onDone}
        footer={
          <>
            <button type="button" className="btn" onClick={onDone}>
              Close
            </button>
            <Link className="btn primary" to={`/f/${added.id}`}>
              Open the file
            </Link>
          </>
        }
      >
        <Notices notices={added.notices} />
      </Modal>
    );
  }
  return (
    <Modal
      title="Add a file"
      onClose={onClose}
      busy={busy}
      failure={failure}
      footer={
        <>
          <button type="button" className="btn" onClick={onClose} disabled={busy}>
            Cancel
          </button>
          <button
            type="button"
            className="btn primary"
            disabled={!file || busy}
            data-testid="add-file-submit"
            onClick={() => {
              if (file) void submit(file);
            }}
          >
            {busy && stillWorking ? 'Still adding…' : 'Add file'}
          </button>
        </>
      }
    >
      <FileDrop
        accept=".xlsx,.docx"
        acceptsDrop={false}
        inputTestId="add-file-input"
        onFiles={(files) => setFile(files[0] ?? null)}
      >
        <Upload size={20} />
        <div className="mt-sm">
          {file ? file.name : 'Choose an Excel workbook (.xlsx) or Word document (.docx)'}
        </div>
      </FileDrop>
      <div className="small muted">
        The file becomes version 1 of {T.main}. Later changes go through drafts and change requests.
      </div>
    </Modal>
  );
}
