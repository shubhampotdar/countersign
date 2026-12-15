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
import { readAbout, sameAs, useKeyedAttempt } from '../../api/keyed-attempt';
import { AttemptNotice } from '../../components/AttemptNotice';
import { KEPT } from '../../kept';
import { useToast } from '../../toast';
import { acceptFor, FILE_KINDS } from '../../../engine/browser';
import { BusyButton } from '../../components/BusyButton';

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
  const [shown, setAdded] = useState<{ id: number; notices: string[] } | null>(null);
  const { busy, failed, failure, run, stillWorking, onStillWorking } = useAction({
    inDialog: true,
  });
  const added = (record: { id: number; name: string; notices: string[] }): void => {
    toast('ok', `${record.name} added to ${T.main}`);
    refreshBoot();
    // what reading it could not represent is read here, before anyone works on the file
    if (record.notices.length) setAdded({ id: record.id, notices: record.notices });
    else onDone();
  };
  // a new file whose answer was lost keeps its key until the server says what became of it:
  // found done (here, or opening this again after a reload), it is said added
  const attempt = useKeyedAttempt(
    KEPT.keyed('add-file', workspaceId),
    readAbout,
    (_about, answer) => {
      const record = addFile.response.safeParse(answer);
      if (record.success) added(record.data);
      else onDone();
    },
  );
  const submit = (chosen: File): Promise<boolean> => {
    const about = { name: chosen.name, size: chosen.size, modified: chosen.lastModified };
    const key = attempt.begin(about, sameAs(about));
    return run(
      async () => {
        const form = new FormData();
        form.append('file', chosen);
        form.append('message', 'First version');
        const record = await call(addFile, {
          params: { id: workspaceId },
          form,
          onStillWorking,
          idempotencyKey: key,
        });
        attempt.end();
        added(record);
      },
      (e) => attempt.failed(e),
    );
  };
  if (shown) {
    return (
      <Modal
        title="File added"
        onClose={onDone}
        footer={
          <>
            <button type="button" className="btn" onClick={onDone}>
              Close
            </button>
            <Link className="btn primary" to={`/f/${shown.id}`}>
              Open the file
            </Link>
          </>
        }
      >
        <Notices notices={shown.notices} />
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
          <BusyButton type="button" className="btn" onClick={onClose} busy={busy} quiet>
            Cancel
          </BusyButton>
          <BusyButton
            type="button"
            className="btn primary"
            busy={busy}
            failed={failed}
            disabled={!file}
            data-testid="add-file-submit"
            onClick={() => {
              if (file) void submit(file);
            }}
          >
            {busy && stillWorking ? 'Still adding…' : 'Add file'}
          </BusyButton>
        </>
      }
    >
      <AttemptNotice
        outcome={attempt.outcome}
        onCheckAgain={attempt.checkAgain}
        onClear={attempt.end}
        what="new file"
        // the workspace's files are on the page behind this dialog
        check={{ look: 'the workspace’s files' }}
        // after a reload the attempt is still asked about, but the chosen file is gone
        kept={file ? 'The file you chose is still here.' : undefined}
        testId="add-file-attempt"
      />
      <FileDrop
        accept={acceptFor()}
        acceptsDrop={false}
        inputTestId="add-file-input"
        onFiles={(files) => setFile(files[0] ?? null)}
      >
        <Upload size={20} />
        <div className="mt-sm">
          {file
            ? file.name
            : `Choose an Excel ${FILE_KINDS.xlsx.noun} or Word ${FILE_KINDS.docx.noun}`}
        </div>
      </FileDrop>
      <div className="small muted">
        The file becomes version 1 of {T.main}. Later changes go through drafts and change requests.
      </div>
    </Modal>
  );
}
