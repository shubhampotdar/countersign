/**
 * Adding a version to a draft by uploading a copy edited in Excel or Word. The upload is made on
 * the version that was newest when the file was chosen. If another arrived first, the server
 * refuses it (409): the chosen file is dropped, since it was edited from the older version, and
 * the card names the newer one, who added it, and offers it to download and edit instead.
 */
import { useState, type ReactElement } from 'react';
import { Download, Upload, Wand2 } from 'lucide-react';
import { FILE_KINDS, type FileKind } from '../../../engine/browser';
import { acceptForVersion, otherKindWords } from '../../file-names';
import { T } from '../../../shared/glossary';
import { sampleEdit } from '../../../shared/api/demo';
import { uploadDraftVersion } from '../../../shared/api/drafts';
import { call, download } from '../../api/call';
import { DownloadButton, VersionDownload } from '../../components/DownloadButton';
import { conflictReason, errorCode, type ApiError } from '../../api/client';
import { wayOut, type ConflictPlan } from '../../api/conflicts';
import { useAction } from '../../api/hooks';
import { useExpectedVersion } from '../../api/useExpectedVersion';
import { FileDrop } from '../../components/FileDrop';
import { Notices } from '../../components/Notices';
import { Person, Time } from '../../components/ui';
import { useInstance } from '../../identity/IdentityProvider';
import { useToast } from '../../toast';
import { useSession } from '../../session';
import { KnownPeople } from '../../people';
import { useNewerVersion } from './useNewerVersion';
import { readAbout, sameAs, useKeyedAttempt } from '../../api/keyed-attempt';
import { AttemptNotice } from '../../components/AttemptNotice';
import { KEPT } from '../../kept';
import { takeLostFocus } from '../../components/focus-landing';
import { BusyButton } from '../../components/BusyButton';

/** Every refusal of an upload as out of date drops the chosen file and loads the draft again. */
const ON_CONFLICT: ConflictPlan<'drop-the-file'> = {
  head_moved: 'drop-the-file',
  main_moved: 'drop-the-file',
  request_not_open: 'drop-the-file',
  draft_not_active: 'drop-the-file',
  copy_expired: 'drop-the-file',
  merge_blocked: 'drop-the-file',
  unresolved_conflicts: 'drop-the-file',
  self_check_failed: 'drop-the-file',
  already_exists: 'drop-the-file',
  unchanged: 'drop-the-file',
  webhook_inactive: 'drop-the-file',
  changed_since_shown: 'drop-the-file',
  in_progress: 'drop-the-file',
  other: 'drop-the-file',
};

export function UploadCard({
  draftId,
  headVersionId,
  kind,
  fileName,
  onDone,
  onDraftClosed,
}: {
  draftId: number;
  /** the draft's newest version on screen: if another arrives first, the server refuses (409) */
  headVersionId: number;
  kind: FileKind;
  fileName: string;
  onDone: () => void;
  /**
   * the draft closed meanwhile, in the server's words: the page loading again takes this card
   * away, so the page says them where the card was
   */
  onDraftClosed?: (words: string) => void;
}): ReactElement {
  const toast = useToast();
  const [file, setFile] = useState<File | null>(null);
  const [message, setMessage] = useState('');
  /** what reading the last upload could not represent: stays until the next upload */
  /** what the uploaded version's file says of itself, until the page shows that version as the newest */
  const [notices, setNotices] = useState<{ versionId: number; said: readonly string[] } | null>(
    null,
  );
  const instance = useInstance();
  const { userId } = useSession();
  const { busy, failed, run, stillWorking, onStillWorking } = useAction();
  const expected = useExpectedVersion(headVersionId);
  const arrived = useNewerVersion(draftId);
  /** why the last upload was refused, when not for a newer version (named below) */
  const [refusedWith, setRefusedWith] = useState<string | null>(null);
  // a file of the other kind (dropped, or picked with the filter off) is named, and not sent
  const otherKind = file ? otherKindWords(fileName, kind, file.name) : null;
  const choose = (chosen: File | null): void => {
    setFile(chosen);
    arrived.clear();
    setRefusedWith(null);
    // a new file is a new start: it was edited from the version newest now
    expected.end();
    if (chosen) expected.begin();
  };
  // an upload whose answer was lost keeps its key until the server says what became of it: found
  // done (here, or on coming back after a reload), the draft loads again with the new version
  const attempt = useKeyedAttempt(KEPT.keyed('upload', draftId), readAbout, () => {
    toast('ok', 'New version added to the draft');
    setFile(null);
    expected.end();
    setMessage('');
    onDone();
  });
  const submit = (chosen: File): Promise<boolean> => {
    const about = {
      on: expected.id,
      name: chosen.name,
      size: chosen.size,
      modified: chosen.lastModified,
    };
    const key = attempt.begin(about, sameAs(about));
    return run(async () => {
      const form = new FormData();
      form.append('file', chosen);
      form.append('message', message);
      form.append('headVersionId', String(expected.id));
      setNotices(null);
      const version = await call(uploadDraftVersion, {
        params: { id: draftId },
        form,
        onStillWorking,
        idempotencyKey: key,
      });
      attempt.end();
      setNotices({ versionId: version.id, said: version.notices });
      toast('ok', 'New version added to the draft');
      setFile(null);
      expected.end();
      setMessage('');
      onDone();
    }, refused);
  };
  // refused as out of date (a newer version, or the draft closed): the chosen file was edited from
  // a version that is no longer the newest, so it goes; the page loads again to show why
  const refused = (error: ApiError): boolean => {
    if (attempt.failed(error)) return true;
    // too large, or the other kind of workbook inside: said in the card, and the same file is not
    // offered to send again; ran out of time and not made: said the same way, the file kept
    const code = errorCode(error);
    if (code === 'too_large' || code === 'timed_out' || code === 'file_kind_mismatch') {
      setRefusedWith(error.message);
      return true;
    }
    if (wayOut(ON_CONFLICT, error) === null) return false;
    // said in the card, where focus lands, rather than in a toast that goes; a draft closed
    // meanwhile takes the card away when the page loads again, and the draft page says so instead
    if (conflictReason(error) === 'draft_not_active') onDraftClosed?.(error.message);
    if (!arrived.learn(error)) setRefusedWith(error.message);
    setFile(null);
    expected.end();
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
        {/* once the page has this version as its newest, the page says them */}
        <Notices notices={notices && notices.versionId !== headVersionId ? notices.said : []} />
        <AttemptNotice
          outcome={attempt.outcome}
          onCheckAgain={attempt.checkAgain}
          onClear={attempt.end}
          what="upload"
          check={{ link: { words: 'See the draft’s versions', href: '#draft-versions' } }}
          // after a reload the attempt is still asked about, but the chosen file is gone
          kept={file ? 'The file you chose is still here.' : undefined}
          testId="upload-attempt"
        />
        {refusedWith !== null ? (
          <div
            className="banner warn small"
            role="alert"
            data-testid="upload-refused"
            tabIndex={-1}
            ref={takeLostFocus}
          >
            {refusedWith} Your file was not uploaded.
          </div>
        ) : null}
        {arrived.newer ? (
          <div
            className="banner warn small"
            role="alert"
            data-testid="upload-newer"
            tabIndex={-1}
            ref={takeLostFocus}
          >
            {arrived.newer.authorId === userId ? (
              // their own: perhaps this very file, sent before an answer was lost
              <span>
                You added version {arrived.newer.number} <Time iso={arrived.newer.createdAt} />, in
                this window or another, so this file was not uploaded on top of it. If version{' '}
                {arrived.newer.number} already holds these changes, there is nothing more to do;
                otherwise make them on version {arrived.newer.number} and upload that.
              </span>
            ) : (
              <span>
                Version {arrived.newer.number} was added by{' '}
                <KnownPeople users={arrived.people}>
                  <Person id={arrived.newer.authorId} withAvatar={false} />
                </KnownPeople>{' '}
                <Time iso={arrived.newer.createdAt} /> while you were editing, so your file was not
                uploaded: it would have replaced their changes. Make your changes on version{' '}
                {arrived.newer.number} and upload that.
              </span>
            )}
            <VersionDownload
              version={arrived.newer}
              fileName={fileName}
              className="btn sm"
              icon={<Download size={13} aria-hidden />}
              words={`Download version ${arrived.newer.number}`}
            />
          </div>
        ) : null}
        <div className="small muted">
          Download the latest version, edit it in {kind === 'xlsx' ? 'Excel' : 'Word'} as usual,
          then upload it here.
        </div>
        <FileDrop
          accept={acceptForVersion(fileName, kind)}
          inputTestId="upload-input"
          onFiles={(files) => choose(files[0] ?? null)}
        >
          <Upload size={20} />
          <div className="mt-sm">
            {file ? (
              <b>{file.name}</b>
            ) : (
              <>Drop your edited {FILE_KINDS[kind].noun} here, or click to choose</>
            )}
          </div>
        </FileDrop>
        {otherKind ? (
          <div className="small warn-text" role="alert" data-testid="upload-other-kind">
            {otherKind}
          </div>
        ) : null}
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
          {/* the demo's server alone makes sample copies; elsewhere the address answers 404 */}
          {instance?.demo ? (
            <DownloadButton
              className="link-btn small row"
              title="Demo helper: a copy of the latest version with a few realistic edits, as if edited in Office"
              get={() => download(sampleEdit, { params: { id: draftId } }, 'sample-edit')}
              label={`Demo: download a sample edited copy of ${fileName}`}
            >
              <Wand2 size={13} /> Demo: download a sample edited copy
            </DownloadButton>
          ) : null}
          <span className="grow" />
          <BusyButton
            type="button"
            className="btn primary"
            // a file refused for its size stays chosen, to see which, but is not sent again
            busy={busy}
            failed={failed}
            disabled={!file || refusedWith !== null || otherKind !== null}
            onClick={() => {
              if (file) void submit(file);
            }}
            data-testid="upload-submit"
          >
            <Upload size={15} />{' '}
            {busy ? (stillWorking ? 'Still uploading…' : 'Uploading…') : 'Upload version'}
          </BusyButton>
        </div>
      </div>
    </div>
  );
}
