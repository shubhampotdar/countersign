/** Editing a document in the browser: the wording of its paragraphs, with formatting kept. */
import { useEffect, useRef, useState, type ReactElement } from 'react';
import { useNavigate } from 'react-router-dom';
import { Save, Undo2 } from 'lucide-react';
import type { DocModel } from '../../../engine/browser';
import type { DraftPageData } from '../../../shared/api/drafts';
import { editDocumentDraft } from '../../../shared/api/drafts';
import type { VersionView } from '../../../shared/api/records';
import { call } from '../../api/call';
import { useAction } from '../../api/hooks';
import { DocView } from '../../components/doc-diff/DocView';
import { plural } from '../../format';
import { useToast } from '../../toast';
import { DraftMoved, useDraftHead } from './DraftMoved';
import { useSaveAttempt } from './save-attempt';
import { useSession } from '../../session';
import { EditorHeader } from './EditorHeader';
import { keepEdits, readKeptEdits } from './kept-edits';

/** What is kept of a document's edits: each changed paragraph's wording, by its index. */
interface DocEdits {
  blocks: [number, string][];
}

export function DocEditor({
  draft,
  version,
  model,
}: {
  draft: DraftPageData;
  /** the version shown, which the edits are made on */
  version: VersionView;
  model: DocModel;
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
  const current = selected === null ? '' : (edits.get(selected) ?? model.blocks[selected].text);
  const setParagraph = (index: number, text: string): void =>
    setEdits((previous) => {
      const next = new Map(previous);
      // typing the wording back to what it was is no edit at all
      if (text === model.blocks[index].text) next.delete(index);
      else next.set(index, text);
      return next;
    });
  const undoParagraph = (index: number): void =>
    setEdits((previous) => {
      const next = new Map(previous);
      next.delete(index);
      return next;
    });
  const { busy, run, stillWorking, onStillWorking } = useAction();
  const head = useDraftHead(draft, kept?.savingOn ?? version.id);
  const { userId } = useSession();
  const saved = (): void => {
    keepEdits(draft.draft.id, null);
    toast('ok', 'Saved as a new draft version');
    navigate(`/d/${draft.draft.id}`);
  };
  // a save whose answer was lost is asked about, here or after a reload, never guessed
  const attempt = useSaveAttempt(draft.draft.id, saved);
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
  const save = (): Promise<boolean> => {
    const key = attempt.begin(head.headVersionId);
    return run(
      async () => {
        await call(editDocumentDraft, {
          params: { id: draft.draft.id },
          onStillWorking,
          idempotencyKey: key,
          body: {
            blocks: [...edits.entries()].map(([index, text]) => ({ index, text })),
            message,
            // what was edited: if another version arrived since, the server refuses (409)
            headVersionId: head.headVersionId,
          },
        });
        attempt.end();
        saved();
      },
      (error) => attempt.failed(error) || head.moved(error),
    );
  };
  return (
    <div className="page wide">
      <EditorHeader
        draft={draft}
        detail={<>· {draft.file.name}</>}
        message={message}
        onMessage={setMessage}
      >
        <button
          type="button"
          className="btn primary"
          // held while the last save's outcome is being asked for, or cannot be told
          disabled={
            !edits.size ||
            busy ||
            head.stopped !== null ||
            // based on a version that is no longer the newest: refused again until put on it
            head.newer !== null ||
            attempt.outcome.state === 'checking' ||
            attempt.outcome.state === 'unknown'
          }
          onClick={() => void save()}
          data-testid="save-doc-edits"
        >
          <Save size={15} />{' '}
          {busy || attempt.outcome.state === 'checking'
            ? stillWorking || attempt.outcome.state === 'checking'
              ? 'Still saving…'
              : 'Saving…'
            : `Save ${edits.size ? plural(edits.size, 'paragraph') : ''} as new version`}
        </button>
      </EditorHeader>
      <DraftMoved
        draftId={draft.draft.id}
        head={head}
        me={userId}
        outcome={attempt.outcome}
        onCheckAgain={attempt.checkAgain}
      />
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
                  aria-label={`Paragraph ${selected + 1}`}
                  onChange={(e) => setParagraph(selected, e.target.value)}
                  data-testid="para-editor"
                />
                {edits.has(selected) ? (
                  <button type="button" className="btn sm" onClick={() => undoParagraph(selected)}>
                    <Undo2 size={13} /> Undo changes to this paragraph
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
