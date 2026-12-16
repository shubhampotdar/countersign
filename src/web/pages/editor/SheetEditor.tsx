/** Editing a workbook in the browser: typing into cells, inserting and deleting rows, then saving. */
import { useEffect, useMemo, useRef, useState, type ReactElement } from 'react';
import { useNavigate } from 'react-router-dom';
import { Info, Save, Undo2 } from 'lucide-react';
import type { SheetModel, WorkbookModel } from '../../../engine/browser';
import type { DraftPageData } from '../../../shared/api/drafts';
import { editWorkbookDraft, rebaseDraft } from '../../../shared/api/drafts';
import type { VersionView } from '../../../shared/api/records';
import { call } from '../../api/call';
import { useAction } from '../../api/hooks';
import { cellKey, parseA1, plainAxis, type Selection } from '../../components/sheet-grid/addresses';
import type { ApiError } from '../../api/client';
import { typedRefusal } from '../../typed-refusal';
import { Grid } from '../../components/sheet-grid/Grid';
import type { SelectedBy } from '../../components/sheet-grid/GridCell';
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
import { FormulaBar } from './FormulaBar';
import { spreadBlock, type PastedBlock } from './pasted-block';
import { anySince, sentWhereNow, sheetEditsSince, type SheetEditsNow } from './edits-since';
import { keepEdits, readKeptEdits } from './kept-edits';
import { canDiscard, canUndo, discarded, discardLabel, undoLabel, undone } from './owned-edits';
import { BusyButton } from '../../components/BusyButton';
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

/** A typed cell's place: its sheet and cell, as one key. */
function cellPlace(sheet: string, key: string): string {
  return JSON.stringify([sheet, key]);
}

/** Every typed cell as one place, keyed by sheet and cell, for the rule both editors share. */
function flat(typed: TypedCells): Map<string, string> {
  return new Map(
    Object.entries(typed).flatMap(([sheet, cells]) =>
      Object.entries(cells).map(([key, input]) => [cellPlace(sheet, key), input] as const),
    ),
  );
}

/** Places back as typed cells, by sheet. */
function byCell(places: ReadonlyMap<string, string>): TypedCells {
  const typed: Record<string, Record<string, string>> = {};
  for (const [place, input] of places) {
    const [sheet, key] = JSON.parse(place) as [string, string];
    typed[sheet] = { ...typed[sheet], [key]: input };
  }
  return typed;
}

/**
 * The edits with what the formula bar holds for the selected cell, typed but not yet entered. It
 * is kept as Excel keeps it: when the person leaves the bar, picks another cell or sheet, or saves.
 */
function withBarText(
  typed: TypedCells,
  sheet: SheetModel,
  selected: Selection | null,
  text: string,
): TypedCells {
  if (!selected) return typed;
  const key = cellKey(selected.r, selected.c);
  const original = rawInput(sheet.cells[key]);
  if (text === (typed[sheet.name]?.[key] ?? original)) return typed;
  const cells = { ...typed[sheet.name] };
  if (text === original) delete cells[key];
  else cells[key] = text;
  return { ...typed, [sheet.name]: cells };
}

/** What a save of the workbook sent, as kept with its attempt; null if it does not read as one. */
function sheetSent(sent: unknown): SheetEditsNow | null {
  if (typeof sent !== 'object' || sent === null) return null;
  const { typed, rowEdits, message, before } = sent as Partial<SheetEditsNow>;
  if (typeof typed !== 'object' || typed === null || !Array.isArray(rowEdits)) return null;
  return {
    typed,
    rowEdits,
    message: typeof message === 'string' ? message : '',
    before: typeof before === 'object' && before !== null ? before : undefined,
  };
}

export function SheetEditor({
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
  model: WorkbookModel;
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
  const { busy, failed, run, stillWorking, onStillWorking } = useAction();
  // edits kept from before (a reload, or leaving and coming back) on this same version
  const [kept] = useState(() => {
    const found = readKeptEdits<SheetEdits>(draft.draft.id, 'xlsx');
    return found?.openedOn === version.id ? found : null;
  });
  const head = useDraftHead(draft, kept?.savingOn ?? version.id);
  const { userId } = useSession();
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
  /**
   * an input the server would not read, in its words: said beside the cell until what was typed
   * there changes, and Save is held meanwhile (it would be refused the same way)
   */
  const [refusedInput, setRefusedInput] = useState<{
    sheet: string;
    key: string;
    input: string;
    words: string;
  } | null>(null);
  const refusedNow =
    refusedInput && typed[refusedInput.sheet]?.[refusedInput.key] === refusedInput.input
      ? refusedInput
      : null;
  const sheet = sheets[sheetIndex];
  const sheetTyped = typed[sheet.name];
  const editedMap = useMemo(() => new Map(Object.entries(sheetTyped ?? {})), [sheetTyped]);
  // the same axes until the sheet's size changes, so typing redraws no cell
  const rows = useMemo(() => plainAxis(sheet.rowCount, EXTRA_ROWS), [sheet.rowCount]);
  const cols = useMemo(() => plainAxis(sheet.colCount, EXTRA_COLS), [sheet.colCount]);
  // the one source of what is typed: the cells entered, with what the bar holds for its cell not yet
  // entered. Every path that keeps or sends the edits (a reload, Save, a save finishing while more
  // was typed, Discard, another sheet) goes by it, never by `typed` alone
  const typedNow = useMemo(
    () => withBarText(typed, sheet, selected, text),
    [typed, sheet, selected, text],
  );
  /** keeps what the bar holds in its cell, and gives the edits with it */
  const keepBar = (): TypedCells => {
    if (typedNow !== typed) setTyped(typedNow);
    return typedNow;
  };
  const editCount =
    Object.values(typedNow).reduce((n, cells) => n + Object.keys(cells).length, 0) +
    rowEdits.length;
  const savingOn = head.headVersionId;
  // closing the tab now would lose nothing (the edits are kept past it), but it asks first
  useWarnBeforeLeaving(editCount > 0 || message !== '');
  const keptCount =
    Object.values(kept?.edits.typed ?? {}).reduce((n, cells) => n + Object.keys(cells).length, 0) +
    (kept?.edits.rowEdits.length ?? 0);
  // the edits as they are now, for a save that finishes after more was typed
  const latest = useRef({ typed: typedNow, rowEdits, message, sheets });
  useEffect(() => {
    latest.current = { typed: typedNow, rowEdits, message, sheets };
  });
  /**
   * A save went through. Its own edits (`sent`) are done with, and nothing else: what was typed
   * since stays, put on the version it made, and the editor opens there saying so. With nothing
   * typed since, the editor leaves for the draft.
   */
  const saved = (sent: unknown, made: VersionView | null): void => {
    const now = latest.current;
    const before = sheetSent(sent);
    const left = before
      ? sheetEditsSince(before, now, (name, key) =>
          rawInput(now.sheets.find((s) => s.name === name)?.cells[key]),
        )
      : null;
    if (left && anySince(left)) {
      // the version it made, or (if the answer did not say) the one shown, with the newer offered
      const on = made?.id ?? version.id;
      keepEdits(draft.draft.id, {
        kind: 'xlsx',
        openedOn: on,
        savingOn: on,
        edits: { typed: left.typed, rowEdits: [...left.rowEdits] },
        message: left.message,
      });
      // already open on the version it made (reloaded meanwhile): what is left is put here, as the
      // editor does not open again
      if (on === version.id) {
        setTyped(left.typed);
        setRowEdits([...left.rowEdits]);
        setSheets(replayRows(copySheets(model), left.rowEdits));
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
  // every edit is kept at once, so nothing but the person (saving or discarding) loses it
  useEffect(() => {
    keepEdits(
      draft.draft.id,
      editCount || message
        ? {
            kind: 'xlsx',
            openedOn: version.id,
            savingOn,
            edits: { typed: typedNow, rowEdits },
            message,
          }
        : null,
    );
  }, [draft.draft.id, version.id, savingOn, typedNow, rowEdits, message, editCount]);

  const inputFor = (r: number, c: number): string => {
    const key = cellKey(r, c);
    return sheetTyped?.[key] ?? rawInput(sheet.cells[key]);
  };
  const [pasted, setPasted] = useState<PastedBlock | null>(null);
  const selectCell = (selection: Selection, by: SelectedBy = 'keyboard'): void => {
    keepBar();
    // what a paste said is about the cell it was pasted at
    setPasted(null);
    setSelected(selection);
    if (by === 'pointer') setTypingAt(selection);
    setText(inputFor(selection.r, selection.c));
  };
  const commit = (moveDown: boolean): void => {
    if (!selected) return;
    keepBar();
    if (moveDown) selectCell({ r: selected.r + 1, c: selected.c, side: 'new' });
  };
  const pasteBlock = (block: string[][]): void => {
    if (!selected || heldFor !== null) return;
    // the bound the grid offers for typing: the used range and the empty rows and columns past it
    const put = spreadBlock(
      block,
      selected,
      { rows: rows.length, cols: cols.length },
      sheet.merges,
    );
    setPasted(put);
    if (put.kind === 'refused') return;
    const withBar = keepBar();
    setTyped({ ...withBar, [sheet.name]: { ...withBar[sheet.name], ...put.cells } });
    setText(put.cells[cellKey(selected.r, selected.c)] ?? '');
  };
  const shiftRows = (at: number, delta: 1 | -1): void => {
    if (heldFor !== null) return;
    const withBar = keepBar();
    // the selected cell now holds what the shift put there: the bar shows that, not what it held
    if (selected) {
      const key = cellKey(selected.r, selected.c);
      const moved = shiftTyped(withBar[sheet.name] ?? {}, at, delta);
      setText(moved[key] ?? rawInput(shiftSheet(sheet, at, delta).cells[key]));
    }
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
  // a save whose outcome is not known owns what it sent: Discard and Undo take back only what was
  // typed since, and say so (owned-edits.ts, one rule for both editors); once the outcome is known,
  // they take back everything not saved
  const pendingSent = sheetSent(attempt.sending);
  const sentNow = pendingSent ? sentWhereNow(pendingSent, rowEdits) : null;
  const rowsSinceSent = rowEdits.length !== (pendingSent?.rowEdits.length ?? 0);
  const discard = (): void => {
    const left = byCell(discarded(pendingSent ? flat(pendingSent.typed) : null));
    setTyped(left);
    const rowsKept = pendingSent?.rowEdits ?? [];
    const restored = replayRows(copySheets(model), rowsKept);
    setRowEdits([...rowsKept]);
    setSheets(restored);
    // the bar shows what the selected cell holds once the rows are taken back too, never what a
    // discarded insert had shifted there (that would read as a change, and be saved as one)
    if (selected) {
      const key = cellKey(selected.r, selected.c);
      setText(left[sheet.name]?.[key] ?? rawInput(restored[sheetIndex]?.cells[key]));
    }
  };
  const mayDiscard = canDiscard(flat(typedNow), sentNow ? flat(sentNow) : null) || rowsSinceSent;
  // Undo on the selected cell: what was typed there since the send, or every edit there once known
  const place = selected ? JSON.stringify([sheet.name, cellKey(selected.r, selected.c)]) : null;
  const mayUndo = place !== null && canUndo(flat(typedNow), sentNow ? flat(sentNow) : null, place);
  const undoCell = (): void => {
    if (!place || !selected) return;
    const left = byCell(undone(flat(typedNow), sentNow ? flat(sentNow) : null, place));
    setTyped(left);
    setText(
      left[sheet.name]?.[cellKey(selected.r, selected.c)] ??
        rawInput(sheet.cells[cellKey(selected.r, selected.c)]),
    );
  };
  // the server would not read what was typed into one cell: that cell is selected, with what was
  // typed in the formula bar to correct, and every other edit kept
  const refusedTyping = (error: ApiError): boolean => {
    const refused = typedRefusal(error);
    const at = refused ? parseA1(refused.addr) : null;
    const index = refused ? sheets.findIndex((s) => s.name === refused.sheet) : -1;
    if (!refused || !at || index < 0) return false;
    const key = cellKey(at.r, at.c);
    const input = typed[refused.sheet]?.[key];
    if (input === undefined) return false;
    setRefusedInput({ sheet: refused.sheet, key, input, words: refused.words });
    setSheetIndex(index);
    const selection: Selection = { r: at.r, c: at.c, side: 'new' };
    setSelected(selection);
    setTypingAt(selection);
    setText(input);
    return true;
  };
  /** sends the edits: on the version they were made on, or put on a newer one (`onto`) */
  const save = (onto?: Onto): Promise<boolean> => {
    const edits = keepBar();
    const before = Object.fromEntries(
      Object.entries(edits).map(([name, cells]) => {
        const shown = sheets.find((s) => s.name === name);
        return [
          name,
          Object.fromEntries(Object.keys(cells).map((k) => [k, rawInput(shown?.cells[k])])),
        ];
      }),
    );
    const sending: SheetEditsNow = { typed: edits, rowEdits, message, before };
    const key = attempt.begin(onto?.newer.id ?? head.headVersionId, sending);
    const options = { params: { id: draft.draft.id }, onStillWorking, idempotencyKey: key };
    return run(
      async () => {
        const made = onto
          ? // a merge, the server's: the version they were made on is its base (PutOnNewerChoice)
            await call(rebaseDraft, {
              ...options,
              body: {
                editedOn: version.id,
                onto: onto.newer.id,
                edits: cellEdits(edits, rowEdits),
                resolutions: onto.resolutions,
                message,
              },
            })
          : await call(editWorkbookDraft, {
              ...options,
              body: {
                edits: cellEdits(edits, rowEdits),
                message,
                // what was edited: if another version arrived since, the server refuses (409)
                headVersionId: head.headVersionId,
              },
            });
        attempt.end();
        saved(sending, made);
      },
      (error) =>
        attempt.failed(error) ||
        (onto?.refused(error) ?? false) ||
        head.moved(error) ||
        refusedTyping(error),
    );
  };
  // the edits go on a newer version by a merge, its clashes decided first, and are saved there
  const putOn: PutOnNewer = {
    editedOn: version,
    edits: () => ({ edits: cellEdits(typedNow, rowEdits), blocks: [] }),
    save: (onto) => save(onto),
  };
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
        <button type="button" className="btn" disabled={!mayDiscard} onClick={discard}>
          <Undo2 size={15} /> {discardLabel(pendingSent !== null)}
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
            !editCount ||
            head.stopped !== null ||
            // based on a version that is no longer the newest: refused again until put on it
            head.newer !== null ||
            refusedNow !== null
          }
          onClick={() => void save()}
          data-testid="save-edits"
        >
          <Save size={15} /> {`Save ${editCount ? plural(editCount, 'change') : ''} as new version`}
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
      {sayKept && keptCount > 0 && editCount > 0 ? (
        <KeptEditsBack what={plural(keptCount, 'change')} />
      ) : null}
      {heldFor === null ? null : <TypingHeld onto={heldFor} />}
      <div className="banner info small mb">
        <Info size={15} /> Type a number, text, a date (2027-01-31), a time (9:30) or a formula
        starting with =. To keep something as text, put an apostrophe first. Formulas are
        recalculated when you save. Inserting a row shifts references below it exactly as Excel
        does.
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
            onLeave={keepBar}
            onRevert={() => {
              if (selected) setText(inputFor(selected.r, selected.c));
            }}
            onShiftRows={shiftRows}
            onPasteBlock={pasteBlock}
            describedBy={refusedNow ? 'cell-refused' : undefined}
            held={heldFor !== null}
          />
          <output
            className={pasted?.kind === 'refused' ? 'field-error small' : 'small muted'}
            data-testid="pasted-block"
          >
            {pasted?.said}
          </output>
          {mayUndo && heldFor === null ? (
            <button type="button" className="btn sm" onClick={undoCell}>
              <Undo2 size={13} /> {undoLabel('cell', pendingSent !== null)}
            </button>
          ) : null}
          {refusedNow ? (
            <div
              className="banner warn small"
              role="alert"
              id="cell-refused"
              data-testid="cell-refused"
            >
              {refusedNow.words} What you typed is kept here, and your other edits are unchanged:
              correct it, press Enter, then save.
            </div>
          ) : null}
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
                    keepBar();
                    setSheetIndex(i);
                    setSelected(null);
                    // no cell is selected on the sheet opened: the bar holds nothing of the one left
                    setText('');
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
