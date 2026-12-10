/** Editing a workbook in the browser: typing into cells, inserting and deleting rows, then saving. */
import { useEffect, useMemo, useState, type ReactElement } from 'react';
import { useNavigate } from 'react-router-dom';
import { Info, Save, Undo2 } from 'lucide-react';
import type { SheetModel, WorkbookModel } from '../../../engine/browser';
import type { DraftPageData } from '../../../shared/api/drafts';
import { editWorkbookDraft } from '../../../shared/api/drafts';
import type { VersionView } from '../../../shared/api/records';
import { call } from '../../api/call';
import { useAction } from '../../api/hooks';
import { cellKey, plainAxis, type Selection } from '../../components/sheet-grid/addresses';
import { Grid } from '../../components/sheet-grid/Grid';
import type { SelectedBy } from '../../components/sheet-grid/GridCell';
import { plural } from '../../format';
import { useToast } from '../../toast';
import { DraftMoved, useDraftHead } from './DraftMoved';
import { EditorHeader } from './EditorHeader';
import { FormulaBar } from './FormulaBar';
import { keepEdits, readKeptEdits } from './kept-edits';
import {
  cellEdits,
  copySheets,
  rawInput,
  replayRows,
  shiftSheet,
  shiftTyped,
  type RowEdit,
  type TypedCells,
} from './sheet-edits';

/** Empty rows and columns past the used range, so there is room to type into. */
const EXTRA_ROWS = 5;
const EXTRA_COLS = 2;

/** What is kept of a workbook's edits: cells typed, and rows inserted or deleted, in order. */
interface SheetEdits {
  typed: TypedCells;
  rowEdits: RowEdit[];
}

export function SheetEditor({
  draft,
  version,
  model,
}: {
  draft: DraftPageData;
  /** the version shown, which the edits are made on */
  version: VersionView;
  model: WorkbookModel;
}): ReactElement {
  const navigate = useNavigate();
  const toast = useToast();
  const { busy, run, stillWorking, onStillWorking } = useAction();
  // edits kept from before (a reload, or leaving and coming back) on this same version
  const [kept] = useState(() => {
    const found = readKeptEdits<SheetEdits>(draft.draft.id, 'xlsx');
    return found?.openedOn === version.id ? found : null;
  });
  const head = useDraftHead(draft, kept?.savingOn ?? version.id);
  const [sheets, setSheets] = useState<SheetModel[]>(() =>
    replayRows(copySheets(model), kept?.edits.rowEdits ?? []),
  );
  const [sheetIndex, setSheetIndex] = useState(0);
  const [selected, setSelected] = useState<Selection | null>(null);
  // a cell clicked, or Enter pressed on it, is ready to type into; the arrow keys only move
  const [typingAt, setTypingAt] = useState<Selection | null>(null);
  const [typed, setTyped] = useState<TypedCells>(() => kept?.edits.typed ?? {});
  const [rowEdits, setRowEdits] = useState<RowEdit[]>(() => kept?.edits.rowEdits ?? []);
  const [text, setText] = useState('');
  const [message, setMessage] = useState(() => kept?.message ?? '');
  const sheet = sheets[sheetIndex];
  const sheetTyped = typed[sheet.name];
  const editedMap = useMemo(() => new Map(Object.entries(sheetTyped ?? {})), [sheetTyped]);
  // the same axes until the sheet's size changes, so typing redraws no cell
  const rows = useMemo(() => plainAxis(sheet.rowCount, EXTRA_ROWS), [sheet.rowCount]);
  const cols = useMemo(() => plainAxis(sheet.colCount, EXTRA_COLS), [sheet.colCount]);
  const editCount =
    Object.values(typed).reduce((n, cells) => n + Object.keys(cells).length, 0) + rowEdits.length;
  const savingOn = head.headVersionId;
  // every edit is kept at once, so nothing but the person (saving or discarding) loses it
  useEffect(() => {
    keepEdits(
      draft.draft.id,
      editCount || message
        ? { kind: 'xlsx', openedOn: version.id, savingOn, edits: { typed, rowEdits }, message }
        : null,
    );
  }, [draft.draft.id, version.id, savingOn, typed, rowEdits, message, editCount]);

  const inputFor = (r: number, c: number): string => {
    const key = cellKey(r, c);
    return sheetTyped?.[key] ?? rawInput(sheet.cells[key]);
  };
  const selectCell = (selection: Selection, by: SelectedBy = 'keyboard'): void => {
    setSelected(selection);
    if (by === 'pointer') setTypingAt(selection);
    setText(inputFor(selection.r, selection.c));
  };
  const commit = (moveDown: boolean): void => {
    if (!selected) return;
    const key = cellKey(selected.r, selected.c);
    const original = rawInput(sheet.cells[key]);
    setTyped((current) => {
      const cells = { ...current[sheet.name] };
      if (text === original) delete cells[key];
      else cells[key] = text;
      return { ...current, [sheet.name]: cells };
    });
    if (moveDown) selectCell({ r: selected.r + 1, c: selected.c, side: 'new' });
  };
  const shiftRows = (at: number, delta: 1 | -1): void => {
    setSheets((all) => all.map((s, i) => (i === sheetIndex ? shiftSheet(s, at, delta) : s)));
    setTyped((current) => ({
      ...current,
      [sheet.name]: shiftTyped(current[sheet.name] ?? {}, at, delta),
    }));
    setRowEdits((current) => [
      ...current,
      { kind: delta === 1 ? 'insertRow' : 'deleteRow', sheet: sheet.name, row: at },
    ]);
  };
  const discard = (): void => {
    setTyped({});
    setRowEdits([]);
    setSheets(copySheets(model));
  };
  const save = (): Promise<boolean> =>
    run(async () => {
      await call(editWorkbookDraft, {
        params: { id: draft.draft.id },
        onStillWorking,
        body: {
          edits: cellEdits(typed, rowEdits),
          message,
          // what was edited: if another version arrived since, the server refuses (409)
          headVersionId: head.headVersionId,
        },
      });
      keepEdits(draft.draft.id, null);
      toast('ok', 'Saved as a new draft version');
      navigate(`/d/${draft.draft.id}`);
    }, head.moved);
  const editing = version.draftId
    ? `draft version ${version.number}`
    : `Main version ${version.number} (no draft versions yet)`;

  return (
    <div className="page wide">
      <EditorHeader
        draft={draft}
        detail={
          <>
            · editing {editing} of {draft.file.name}
          </>
        }
        message={message}
        onMessage={setMessage}
        messageTestId="edit-message"
      >
        <button type="button" className="btn" disabled={!editCount} onClick={discard}>
          <Undo2 size={15} /> Discard
        </button>
        <button
          type="button"
          className="btn primary"
          disabled={!editCount || busy || head.stopped !== null}
          onClick={() => void save()}
          data-testid="save-edits"
        >
          <Save size={15} />{' '}
          {busy
            ? stillWorking
              ? 'Still saving…'
              : 'Saving…'
            : `Save ${editCount ? plural(editCount, 'change') : ''} as new version`}
        </button>
      </EditorHeader>
      <DraftMoved draftId={draft.draft.id} head={head} />
      <div className="banner info small mb">
        <Info size={15} /> Type a number, text, a date (2027-01-31) or a formula starting with =.
        Formulas are recalculated when you save. Inserting a row shifts references below it exactly
        as Excel does.
      </div>
      <div
        className="diff-layout no-side"
        style={{ gridTemplateColumns: '1fr', height: 'calc(100vh - 250px)' }}
      >
        <div className="pane">
          <FormulaBar
            selected={selected}
            focusOn={typingAt}
            text={text}
            onText={setText}
            onCommit={commit}
            onRevert={() => {
              if (selected) setText(inputFor(selected.r, selected.c));
            }}
            onShiftRows={shiftRows}
          />
          <Grid
            rows={rows}
            cols={cols}
            before={sheet}
            after={sheet}
            selected={selected}
            onSelect={selectCell}
            onActivate={(selection) => selectCell(selection, 'pointer')}
            edited={editedMap}
            testId="editor-grid"
          />
          <div className="sheet-tabs">
            {sheets.map((s, i) => {
              const edits =
                Object.keys(typed[s.name] ?? {}).length +
                rowEdits.filter((edit) => edit.sheet === s.name).length;
              return (
                <button
                  type="button"
                  key={s.name}
                  className={`sheet-tab ${i === sheetIndex ? 'active' : ''}`}
                  aria-pressed={i === sheetIndex}
                  onClick={() => {
                    setSheetIndex(i);
                    setSelected(null);
                  }}
                >
                  {s.name}
                  {edits > 0 ? <span className="dot">{edits}</span> : null}
                </button>
              );
            })}
          </div>
        </div>
      </div>
    </div>
  );
}
