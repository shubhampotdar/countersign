/** Editing a document in the browser: the wording of its paragraphs, with formatting kept. */
import { useEffect, useRef, useState, type KeyboardEvent, type ReactElement } from 'react';
import { useNavigate } from 'react-router-dom';
import { Save, Undo2 } from 'lucide-react';
import type { DocModel } from '../../../engine/browser';
import type { DraftPageData } from '../../../shared/api/drafts';
import { editDocumentDraft, rebaseDraft } from '../../../shared/api/drafts';
import type { VersionView } from '../../../shared/api/records';
import { call } from '../../api/call';
import { useAction } from '../../api/hooks';
import { DocView } from '../../components/doc-diff/DocView';
import { plural } from '../../format';
import { useToast } from '../../toast';
import { DraftMoved, useDraftHead } from './DraftMoved';
import type { Onto, PutOnNewer } from './PutOnNewerChoice';
import { puttingOn, TypingHeld } from './TypingHeld';
import { KeptEditsBack } from './KeptEditsBack';
import { useWarnBeforeLeaving } from '../../components/useWarnBeforeLeaving';
import { useSaveAttempt } from './save-attempt';
import { useSession } from '../../session';
import { EditorHeader } from './EditorHeader';
import { anySince, docEditsSince, type DocEditsNow } from './edits-since';
import { keepEdits, readKeptEdits } from './kept-edits';
import { BusyButton } from '../../components/BusyButton';
import { canDiscard, canUndo, discarded, discardLabel, undoLabel, undone } from './owned-edits';

/** What is kept of a document's edits: each changed paragraph's wording, by its index. */
interface DocEdits {
  blocks: [number, string][];
}

/** What a save of the document sent, as kept with its attempt; null if it does not read as one. */
function docSent(sent: unknown): DocEditsNow | null {
  if (typeof sent !== 'object' || sent === null) return null;
  const { blocks, message, before } = sent as Partial<DocEditsNow>;
  if (!Array.isArray(blocks)) return null;
  return {
    blocks,
    message: typeof message === 'string' ? message : '',
    before: Array.isArray(before) ? before : undefined,
  };
}

export function DocEditor({
  draft,
  version,
  model,
  onSavedWithMore,
  onNotMade,
  sayKept = true,
}: {
  draft: DraftPageData;
  /** the version shown, which the edits are made on */
  version: VersionView;
  model: DocModel;
  /** a save went through while more was typed: what is left is kept on `made`, to open there */
  onSavedWithMore: (made: VersionView) => void;
  /**
   * the server has nothing under the last save's key: the draft is read again, since a key it has
   * let go (after a day) is answered so too, and a version the save made would then be newer
   */
  onNotMade: () => void;
  /** a line says the kept edits are back; not where the page already says why they are here */
  sayKept?: boolean;
}): ReactElement {
  const navigate = useNavigate();
  const toast = useToast();
  // edits kept from before (a reload, or leaving and coming back) on this same version
  const [kept] = useState(() => {
    const found = readKeptEdits<DocEdits>(draft.draft.id, 'docx');
    return found?.openedOn === version.id ? found : null;
  });
  const [selected, setSelected] = useState<number | null>(null);
  /**
   * each paragraph chosen, by pointer or key, takes the focus to its wording, as the sheet editor's
   * cell takes it to the formula bar: otherwise typing goes nowhere, and the box is past every
   * other paragraph in the Tab order
   */
  const [chosen, setChosen] = useState(0);
  const wording = useRef<HTMLTextAreaElement>(null);
  const saveButton = useRef<HTMLButtonElement>(null);
  useEffect(() => {
    if (chosen) wording.current?.focus();
  }, [chosen]);
  const choose = (index: number): void => {
    setSelected(index);
    setChosen((n) => n + 1);
  };
  const [edits, setEdits] = useState<ReadonlyMap<number, string>>(
    () => new Map(kept?.edits.blocks ?? []),
  );
  const [message, setMessage] = useState(() => kept?.message ?? '');
  // closing the tab now would lose nothing (the edits are kept past it), but it asks first
  useWarnBeforeLeaving(edits.size > 0 || message !== '');
  const keptCount = kept?.edits.blocks.length ?? 0;
  const current = selected === null ? '' : (edits.get(selected) ?? model.blocks[selected].text);
  const setParagraph = (index: number, text: string): void =>
    setEdits((previous) => {
      const next = new Map(previous);
      // typing the wording back to what it was is no edit at all
      if (text === model.blocks[index].text) next.delete(index);
      else next.set(index, text);
      return next;
    });
  const { busy, failed, run, stillWorking, onStillWorking } = useAction();
  const head = useDraftHead(draft, kept?.savingOn ?? version.id);
  const { userId } = useSession();
  // the edits as they are now, for a save that finishes after more was typed
  const latest = useRef({ edits, message });
  useEffect(() => {
    latest.current = { edits, message };
  });
  /**
   * A save went through. Its own edits (`sent`) are done with, and nothing else: what was typed
   * since stays, put on the version it made, and the editor opens there saying so. With nothing
   * typed since, the editor leaves for the draft.
   */
  const saved = (sent: unknown, made: VersionView | null): void => {
    const now = latest.current;
    const before = docSent(sent);
    const left = before
      ? docEditsSince(
          before,
          { blocks: [...now.edits.entries()], message: now.message },
          (index) => model.blocks[index]?.text ?? '',
        )
      : null;
    if (left && anySince(left)) {
      // the version it made, or (if the answer did not say) the one shown, with the newer offered
      const on = made?.id ?? version.id;
      keepEdits(draft.draft.id, {
        kind: 'docx',
        openedOn: on,
        savingOn: on,
        edits: { blocks: left.blocks.map(([index, text]) => [index, text]) },
        message: left.message,
      });
      // already open on the version it made (reloaded meanwhile): what is left is put here, as the
      // editor does not open again
      if (on === version.id) {
        setEdits(new Map(left.blocks));
        setMessage(left.message);
      }
      if (made) onSavedWithMore(made);
      return;
    }
    keepEdits(draft.draft.id, null);
    toast('ok', 'Saved as a new draft version');
    navigate(`/d/${draft.draft.id}`);
  };
  // a save whose answer was lost is asked about, here or after a reload, never guessed
  const attempt = useSaveAttempt(draft.draft.id, saved);
  const notMade = attempt.outcome.state === 'not-made';
  // put on a newer version and saving: typing waits until it is done (TypingHeld)
  const heldFor = puttingOn(attempt.pendingOn, head.headVersionId, head.newer);
  useEffect(() => {
    if (notMade) onNotMade();
  }, [notMade, onNotMade]);
  // a save whose outcome is not known owns what it sent: Discard and Undo take back only what was
  // typed since (owned-edits.ts, one rule for both editors)
  const pendingSent = docSent(attempt.sending);
  const sentBlocks = pendingSent ? new Map(pendingSent.blocks) : null;
  const discard = (): void => setEdits(discarded(sentBlocks));
  const undoParagraph = (index: number): void => setEdits((now) => undone(now, sentBlocks, index));
  const savingOn = head.headVersionId;
  // every edit is kept at once, so nothing but the person (saving or undoing) loses it
  useEffect(() => {
    keepEdits(
      draft.draft.id,
      edits.size || message
        ? {
            kind: 'docx',
            openedOn: version.id,
            savingOn,
            edits: { blocks: [...edits.entries()] },
            message,
          }
        : null,
    );
  }, [draft.draft.id, version.id, savingOn, edits, message]);
  /** sends the edits: on the version they were made on, or put on a newer one (`onto`) */
  const save = (onto?: Onto): Promise<boolean> => {
    const sending: DocEditsNow = {
      blocks: [...edits.entries()],
      message,
      before: [...edits.keys()].map((index) => [index, model.blocks[index]?.text ?? '']),
    };
    const key = attempt.begin(onto?.newer.id ?? head.headVersionId, sending);
    const options = { params: { id: draft.draft.id }, onStillWorking, idempotencyKey: key };
    const blocks = [...edits.entries()].map(([index, text]) => ({ index, text }));
    return run(
      async () => {
        const made = onto
          ? // a merge, the server's: the version they were made on is its base (PutOnNewerChoice)
            await call(rebaseDraft, {
              ...options,
              body: {
                editedOn: version.id,
                onto: onto.newer.id,
                blocks,
                resolutions: onto.resolutions,
                message,
              },
            })
          : await call(editDocumentDraft, {
              ...options,
              body: {
                blocks,
                message,
                // what was edited: if another version arrived since, the server refuses (409)
                headVersionId: head.headVersionId,
              },
            });
        attempt.end();
        saved(sending, made);
      },
      (error) => attempt.failed(error) || (onto?.refused(error) ?? false) || head.moved(error),
    );
  };
  // the edits go on a newer version by a merge, its clashes decided first, and are saved there
  const putOn: PutOnNewer = {
    editedOn: version,
    edits: () => ({
      edits: [],
      blocks: [...edits.entries()].map(([index, text]) => ({ index, text })),
    }),
    save: (onto) => save(onto),
  };
  const backToSave = (e: KeyboardEvent<HTMLDivElement>): void => {
    if (!(e.ctrlKey || e.metaKey) || e.altKey || e.key.toLowerCase() !== 's') return;
    e.preventDefault();
    saveButton.current?.focus();
  };
  return (
    // Ctrl+S (⌘S) from anywhere in the editor goes back to Save, a page of paragraphs away for a
    // keyboard; it does not save, so a key pressed out of habit sends nothing
    // oxlint-disable-next-line jsx-a11y/no-static-element-interactions -- keys from the fields inside it
    <div className="page wide" onKeyDown={backToSave}>
      <EditorHeader
        draft={draft}
        detail={<>· {draft.file.name}</>}
        message={message}
        onMessage={setMessage}
      >
        <button
          type="button"
          className="btn"
          disabled={!canDiscard(edits, sentBlocks)}
          onClick={discard}
        >
          <Undo2 size={15} /> {discardLabel(sentBlocks !== null)}
        </button>
        <BusyButton
          className="btn primary"
          // asking whether the last save went through is part of the save; while that cannot be
          // told, presses are ignored: Save keeps the focus it had either way
          busy={busy || attempt.outcome.state === 'checking'}
          failed={failed}
          busyLabel={
            stillWorking || attempt.outcome.state === 'checking' ? 'Still saving…' : 'Saving…'
          }
          held={attempt.outcome.state === 'unknown'}
          disabled={
            !edits.size ||
            head.stopped !== null ||
            // based on a version that is no longer the newest: refused again until put on it
            head.newer !== null
          }
          onClick={() => void save()}
          data-testid="save-doc-edits"
          ref={saveButton}
        >
          <Save size={15} />{' '}
          {`Save ${edits.size ? plural(edits.size, 'paragraph') : ''} as new version`}
        </BusyButton>
      </EditorHeader>
      <DraftMoved
        draftId={draft.draft.id}
        head={head}
        me={userId}
        outcome={attempt.outcome}
        onCheckAgain={attempt.checkAgain}
        putOn={putOn}
      />
      {sayKept && keptCount > 0 && edits.size > 0 ? (
        <KeptEditsBack what={plural(keptCount, 'paragraph')} />
      ) : null}
      {heldFor === null ? null : <TypingHeld onto={heldFor} />}
      <div className="doc-layout" style={{ height: 'calc(100vh - 200px)' }}>
        <div className="pane">
          <DocView model={model} onSelect={choose} selected={selected} edited={edits} />
        </div>
        <div className="pane">
          <div className="pane-h">Paragraph {selected === null ? '' : selected + 1}</div>
          <div className="pane-b inspector">
            {selected === null ? (
              <div className="small muted">
                Click a paragraph to edit its wording. Formatting and numbering are kept.
              </div>
            ) : (
              <>
                <textarea
                  ref={wording}
                  className="textarea"
                  style={{ minHeight: 260, fontFamily: 'Georgia, serif', fontSize: 14 }}
                  value={current}
                  readOnly={heldFor !== null}
                  aria-label={`Paragraph ${selected + 1}`}
                  onChange={(e) => setParagraph(selected, e.target.value)}
                  data-testid="para-editor"
                  aria-describedby="back-to-save"
                />
                <p className="tiny muted" id="back-to-save" data-testid="back-to-save">
                  Ctrl+S (⌘S on a Mac) goes back to Save.
                </p>
                {heldFor === null && canUndo(edits, sentBlocks, selected) ? (
                  <button type="button" className="btn sm" onClick={() => undoParagraph(selected)}>
                    <Undo2 size={13} /> {undoLabel('paragraph', sentBlocks !== null)}
                  </button>
                ) : null}
              </>
            )}
          </div>
        </div>
      </div>
    </div>
  );
}
