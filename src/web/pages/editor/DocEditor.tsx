/** Editing a document in the browser: the wording of its paragraphs, with formatting kept. */
import { useState, type ReactElement } from 'react';
import { useNavigate } from 'react-router-dom';
import { Save, Undo2 } from 'lucide-react';
import type { DocModel } from '../../../engine/browser';
import type { DraftPageData } from '../../../shared/api/drafts';
import { editDocumentDraft } from '../../../shared/api/drafts';
import { call } from '../../api/call';
import { useAction } from '../../api/hooks';
import { DocView } from '../../components/doc-diff/DocView';
import { plural } from '../../format';
import { useToast } from '../../toast';
import { DraftMoved, useDraftHead } from './DraftMoved';
import { EditorHeader } from './EditorHeader';

export function DocEditor({
  draft,
  model,
}: {
  draft: DraftPageData;
  model: DocModel;
}): ReactElement {
  const navigate = useNavigate();
  const toast = useToast();
  const [selected, setSelected] = useState<number | null>(null);
  const [edits, setEdits] = useState<ReadonlyMap<number, string>>(() => new Map());
  const [message, setMessage] = useState('');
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
  const { busy, run } = useAction();
  const head = useDraftHead(draft);
  const save = (): Promise<boolean> =>
    run(async () => {
      await call(editDocumentDraft, {
        params: { id: draft.draft.id },
        body: {
          blocks: [...edits.entries()].map(([index, text]) => ({ index, text })),
          message,
          // what was edited: if another version arrived since, the server refuses (409)
          headVersionId: head.headVersionId,
        },
      });
      toast('ok', 'Saved as a new draft version');
      navigate(`/d/${draft.draft.id}`);
    }, head.moved);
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
          disabled={!edits.size || busy || head.stopped !== null}
          onClick={() => void save()}
          data-testid="save-doc-edits"
        >
          <Save size={15} /> Save {edits.size ? plural(edits.size, 'paragraph') : ''} as new version
        </button>
      </EditorHeader>
      <DraftMoved draftId={draft.draft.id} head={head} />
      <div className="doc-layout" style={{ height: 'calc(100vh - 200px)' }}>
        <div className="pane">
          <DocView model={model} onSelect={setSelected} selected={selected} edited={edits} />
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
