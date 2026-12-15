/**
 * "This copy was downloaded from Main version 3 on 14 Nov": recognise a copy
 * that went out and came back, and turn it into a draft against exactly that version. A copy from
 * a draft still open goes back into it, but only its author and the workspace's owners may add to
 * someone else's draft: anyone else starts their own from that draft's starting point.
 */
import { useEffect, useState, type ReactElement } from 'react';
import { useNavigate } from 'react-router-dom';
import { FileInput, Fingerprint, GitBranch, Search, Upload } from 'lucide-react';
import { acceptFor, type FileKind } from '../../engine/browser';
import { getDraft } from '../../shared/api/drafts';
import { draftFromCopy, placeCopy, type PlacedCopy } from '../../shared/api/files';
import { call } from '../api/call';
import { wayOut, type ConflictPlan } from '../api/conflicts';
import { T } from '../../shared/glossary';
import { type ApiError } from '../api/client';
import { useAction, useApi } from '../api/hooks';
import { StampState } from './StampState';
import { absTime, clockTime } from '../format';
import { useToast } from '../toast';
import { FileDrop } from './FileDrop';
import { holdUntil, readHeld, stillHeld, writeHeld } from './held-copy';
import { NotKeptNote } from './NotKeptNote';
import { KEPT, keptAcrossReload } from '../kept';
import { readAbout, sameAs, useKeyedAttempt } from '../api/keyed-attempt';
import { AttemptNotice } from './AttemptNotice';
import { Modal } from './Modal';
import { BusyButton } from './BusyButton';

/** The file that was examined, what the server made of it, and until when the server holds it. */
interface Examined {
  fileName: string;
  placed: PlacedCopy;
  until: number;
}

const START_OWN = 'Start your own draft with this file';

function openButtonText({ placed }: Examined, ownDraft: boolean): string {
  if (ownDraft) return START_OWN;
  if (placed.suggestion === 'add-to-draft' && placed.draft) {
    return `Add as a new version of “${placed.draft.name}”`;
  }
  const from = placed.version.draftId ? 'its starting point' : `version ${placed.version.number}`;
  return `Open as a new draft from ${from}`;
}

/** Every refusal of opening a read copy sends the person back to choosing it, to be read afresh. */
const ON_CONFLICT: ConflictPlan<'read-again'> = {
  head_moved: 'read-again',
  main_moved: 'read-again',
  request_not_open: 'read-again',
  draft_not_active: 'read-again',
  copy_expired: 'read-again',
  merge_blocked: 'read-again',
  unresolved_conflicts: 'read-again',
  self_check_failed: 'read-again',
  already_exists: 'read-again',
  unchanged: 'read-again',
  webhook_inactive: 'read-again',
  changed_since_shown: 'read-again',
  in_progress: 'read-again',
  other: 'read-again',
};

export function PlaceCopyModal({
  fileId,
  kind,
  userId,
  mayChangeOthersDrafts,
  onClose,
}: {
  fileId: number;
  kind: FileKind;
  /** who is returning the copy: a draft of theirs takes it back */
  userId: string;
  /** an owner here, who may add to anyone's draft */
  mayChangeOthersDrafts: boolean;
  onClose: () => void;
}): ReactElement {
  const navigate = useNavigate();
  const toast = useToast();
  // a copy read before the page loaded again, with what was typed about it
  const [kept] = useState(() => readHeld(fileId));
  const [reading, setReading] = useState<File | null>(null);
  const [examined, setExamined] = useState<Examined | null>(() =>
    kept && stillHeld(kept, Date.now())
      ? { fileName: kept.fileName, placed: kept.placed, until: kept.until }
      : null,
  );
  /** the name of a copy the server no longer holds, to say so and ask for it again */
  const [lapsed, setLapsed] = useState<string | null>(() =>
    kept && !stillHeld(kept, Date.now()) ? kept.fileName : null,
  );
  const { busy, failed, failure, run, stillWorking, onStillWorking } = useAction({
    inDialog: true,
  });
  const [name, setName] = useState(kept?.name ?? '');
  const [message, setMessage] = useState(kept?.message ?? '');
  // kept as it changes, so a reload finds the copy and the typing as they are now
  useEffect(() => {
    if (examined) writeHeld(fileId, { ...examined, name, message });
    else if (lapsed !== null)
      writeHeld(fileId, { fileName: lapsed, placed: null, until: 0, name, message });
    else writeHeld(fileId, null);
  }, [fileId, examined, lapsed, name, message]);
  const close = (): void => {
    // cancelling throws the copy and the typing away
    writeHeld(fileId, null);
    onClose();
  };
  // the server refused to add to the draft the copy came from
  const [refused, setRefused] = useState(false);
  // whose the draft the copy came from is, when that decides whether it can go back into it
  const intoDraft = examined?.placed.suggestion === 'add-to-draft' ? examined.placed.draft : null;
  const source = useApi(
    getDraft,
    intoDraft && !mayChangeOthersDrafts ? { params: { id: String(intoDraft.id) } } : null,
  );
  const someoneElses = source.data !== null && source.data.draft.createdBy !== userId;
  const ownDraft = intoDraft !== null && (refused || someoneElses);
  const deciding = intoDraft !== null && !mayChangeOthersDrafts && !source.data && !source.error;

  const examine = async (file: File): Promise<void> => {
    setReading(file);
    setExamined(null);
    setRefused(false);
    const form = new FormData();
    form.append('file', file);
    const read = await run(async () => {
      const placed = await call(placeCopy, { params: { id: fileId }, form });
      setExamined({ fileName: file.name, placed, until: holdUntil(Date.now()) });
      setLapsed(null);
      // a name typed for the copy before it had to be chosen again is kept
      setName((typed) => typed || `Returned copy: ${file.name.replace(/\.[^.]+$/, '')}`);
    });
    if (!read) setReading(null);
  };

  // opened as a draft and its answer lost: the key is kept until the server says what became of it;
  // found done (here, or opening this again after a reload), the draft it made opens
  const attempt = useKeyedAttempt(KEPT.keyed('place', fileId), readAbout, (_about, answer) => {
    const opened = draftFromCopy.response.safeParse(answer);
    writeHeld(fileId, null);
    toast('ok', 'Opened as a draft');
    if (opened.success) navigate(`/d/${opened.data.draft.id}`);
  });
  const openAsDraft = async (): Promise<void> => {
    if (!examined) return;
    // their own draft starts where the other draft started
    const versionId =
      ownDraft && examined.placed.draft
        ? examined.placed.draft.baseVersionId
        : examined.placed.version.id;
    const about = { token: examined.placed.token, versionId };
    const key = attempt.begin(about, sameAs(about));
    await run(async () => {
      const opened = await call(draftFromCopy, {
        params: { id: fileId },
        onStillWorking,
        idempotencyKey: key,
        body: {
          token: examined.placed.token,
          versionId,
          name,
          message,
          originalName: examined.fileName,
        },
      });
      attempt.end();
      writeHeld(fileId, null);
      toast('ok', `Opened as draft “${opened.draft.name}”`);
      navigate(`/d/${opened.draft.id}`);
    }, tokenSpent);
  };
  // the hold on a read copy works once, for an hour: past that, the server's words say so and the
  // copy is chosen and read again
  const tokenSpent = (error: ApiError): boolean => {
    if (attempt.failed(error)) return true;
    // someone else's draft: the server's words stay shown, with their own draft offered
    if (error.status === FORBIDDEN && intoDraft) setRefused(true);
    // the copy expired, or the draft or file changed meanwhile: what was read is read again
    if (wayOut(ON_CONFLICT, error) === 'read-again') {
      setLapsed(examined?.fileName ?? null);
      setExamined(null);
      setReading(null);
    }
    return false;
  };

  const canOpen = examined !== null && !examined.placed.unchanged;
  return (
    <Modal
      title="Upload a returned copy"
      onClose={close}
      busy={busy}
      failure={failure}
      width={640}
      footer={
        canOpen ? (
          <>
            <BusyButton type="button" className="btn" onClick={close} busy={busy} quiet>
              Cancel
            </BusyButton>
            <BusyButton
              type="button"
              className="btn primary"
              busy={busy || deciding}
              failed={failed}
              onClick={() => void openAsDraft()}
              data-testid="place-open"
            >
              <GitBranch size={15} />{' '}
              {busy && stillWorking ? 'Still opening…' : openButtonText(examined, ownDraft)}
            </BusyButton>
          </>
        ) : undefined
      }
    >
      <AttemptNotice
        outcome={attempt.outcome}
        onCheckAgain={attempt.checkAgain}
        onClear={attempt.end}
        what="draft from this copy"
        check={{
          look: 'the file’s drafts',
          link: { words: 'See the file’s drafts', href: `/f/${fileId}` },
        }}
        testId="place-attempt"
      />
      {examined ? (
        <PlacedResult
          fileName={examined.fileName}
          until={examined.until}
          placed={examined.placed}
          kind={kind}
          name={name}
          onName={setName}
          message={message}
          onMessage={setMessage}
          ownDraft={ownDraft}
        />
      ) : (
        <>
          {lapsed === null ? null : <Lapsed fileName={lapsed} message={message} />}
          <ChooseCopy kind={kind} busy={busy} reading={reading} onFile={examine} />
        </>
      )}
    </Modal>
  );
}

/** A copy the server no longer holds: said so, with the note kept for when it is chosen again. */
function Lapsed({ fileName, message }: { fileName: string; message: string }): ReactElement {
  return (
    <div className="banner warn small mb" role="alert" data-testid="place-lapsed">
      <div>
        The server no longer holds “{fileName}”: it keeps a returned copy for an hour after reading
        it, and only until a draft is made from it. Choose the file again to go on.
        {message && keptAcrossReload() ? <> Your note is kept: “{message}”.</> : null}
        {message && !keptAcrossReload() ? (
          <>
            {' '}
            Your note is still here: “{message}”. This browser is not keeping it (its storage is
            full or turned off), so reloading the page would lose it.
          </>
        ) : null}
      </div>
    </div>
  );
}

function ChooseCopy({
  kind,
  busy,
  reading,
  onFile,
}: {
  kind: FileKind;
  busy: boolean;
  reading: File | null;
  onFile: (file: File) => void;
}): ReactElement {
  let prompt = `Drop the returned ${kind === 'xlsx' ? 'workbook' : 'document'} here, or click to choose`;
  if (busy) prompt = 'Reading the file…';
  else if (reading) prompt = reading.name;
  return (
    <>
      <div className="small muted">
        A copy that went out (by email, to a lender, to the other side’s counsel) and came back
        edited. {T.main} is not touched: the copy becomes a draft against exactly the version that
        was sent, so you can review it and merge it like any other change.
      </div>
      <FileDrop
        accept={acceptFor(kind)}
        inputTestId="place-input"
        onFiles={(files) => {
          const file = files[0];
          if (file) onFile(file);
        }}
      >
        <Upload size={20} />
        <div className="mt-sm">{prompt}</div>
      </FileDrop>
    </>
  );
}

function PlacedResult({
  fileName,
  until,
  placed,
  kind,
  name,
  onName,
  message,
  onMessage,
  ownDraft,
}: {
  fileName: string;
  /** when the server stops holding it */
  until: number;
  placed: PlacedCopy;
  kind: FileKind;
  name: string;
  onName: (name: string) => void;
  message: string;
  onMessage: (message: string) => void;
  /** it came from someone else's draft, so it starts a draft of its own */
  ownDraft: boolean;
}): ReactElement {
  const version = placed.version;
  const asksForName = !placed.unchanged && (ownDraft || placed.suggestion !== 'add-to-draft');
  return (
    <div className="col" style={{ gap: 12 }} data-testid="place-result">
      <div className="small muted" data-testid="place-file">
        “{fileName}”, held by the server until {clockTime(new Date(until))}
      </div>
      {placed.how === 'stamp' ? (
        <StampedOrigin placed={placed} />
      ) : (
        <GuessedOrigin placed={placed} kind={kind} />
      )}
      <StampState placed={placed} />
      <div className="valbox">
        <div className="tiny muted bold">COMPARED WITH {version.label.toUpperCase()}</div>
        <div className="v" data-testid="place-summary">
          {placed.summary}
        </div>
        {placed.isCurrentMain ? null : (
          <div className="small muted mt-sm">
            {T.main} has moved on since (now version {placed.mainNumber}); when the draft is merged,
            both sets of changes are combined and any clash is shown for a decision.
          </div>
        )}
      </div>
      {placed.unchanged ? (
        <div className="small muted">
          The copy is identical in content to that version; there is nothing to review.
        </div>
      ) : null}
      {asksForName ? (
        <>
          <NotKeptNote />
          <label className="field">
            Draft name
            <input
              className="input"
              value={name}
              onChange={(e) => onName(e.target.value)}
              data-testid="place-name"
            />
          </label>
          <label className="field">
            Note
            <input
              className="input"
              value={message}
              onChange={(e) => onMessage(e.target.value)}
              placeholder="e.g. Tenant’s counsel comments, received 24 Nov"
              data-testid="place-message"
            />
          </label>
        </>
      ) : null}
      {ownDraft && placed.draft ? (
        <div className="small muted">
          <FileInput size={13} /> It came from “{placed.draft.name}”, someone else’s draft, which
          only they and the workspace’s owners can add to. Your own draft starts from where that
          draft started.
        </div>
      ) : null}
      {placed.suggestion === 'new-draft-from-base' ? (
        <div className="small muted">
          <FileInput size={13} /> It came from a draft that is no longer active, so the new draft
          starts from that draft’s starting point.
        </div>
      ) : null}
    </div>
  );
}

/**
 * Where a stamped copy came from. Only a stamp this installation signed, unchanged since, is
 * presented as recognised; one it could not check is what the file says, and no more.
 */
function StampedOrigin({ placed }: { placed: PlacedCopy }): ReactElement {
  const { stamp } = placed;
  const when = (
    <>
      {stamp?.downloadedAt ? <> on {absTime(stamp.downloadedAt)}</> : null}
      {stamp?.downloadedBy ? <> by {stamp.downloadedBy}</> : null}
    </>
  );
  if (!stamp?.verified) {
    return (
      <div className="notice" data-testid="place-origin">
        <Fingerprint size={18} style={{ flex: 'none' }} />
        <div>
          <b>The stamp inside this copy says it was downloaded from {placed.version.label}</b>
          {when}.
          <div className="small mt-sm">
            The stamp could not be checked, so the comparison is against that version as the file
            claims.
          </div>
        </div>
      </div>
    );
  }
  return (
    <div className="verified" data-testid="place-origin">
      <Fingerprint size={18} style={{ flex: 'none' }} />
      <div>
        <b>This copy was downloaded from {placed.version.label}</b>
        {when}.
        <div className="small mt-sm">
          Recognised from the version stamp inside the file, so the comparison is against what was
          sent.
        </div>
      </div>
    </div>
  );
}

const PERCENT = 100;
const FORBIDDEN = 403;

function GuessedOrigin({ placed, kind }: { placed: PlacedCopy; kind: FileKind }): ReactElement {
  const matched = Math.round((placed.similarity ?? 0) * PERCENT);
  const unit = kind === 'xlsx' ? 'cells' : 'paragraphs';
  // a stamp from another file is a stamp all the same: the file is not said to have none
  const why = placed.foreignStamp
    ? 'Its version stamp is from another file, so it was matched by its content.'
    : 'No version stamp in this file.';
  return (
    <div className="notice" data-testid="place-origin">
      <Search size={18} style={{ flex: 'none' }} />
      <div>
        {matched === 0 ? (
          // nothing in common: a guess would only be the newest version, named as if it were found
          <b>
            {why} None of its {unit} match any version of this file: it may be a different document.
          </b>
        ) : (
          <>
            <b>
              {why} Best guess: it is based on {placed.version.label}
            </b>{' '}
            ({matched}% of its {unit} match).
          </>
        )}
        <div className="small mt-sm">
          This is a guess from the content; check the changes before asking for review.
        </div>
      </div>
    </div>
  );
}
