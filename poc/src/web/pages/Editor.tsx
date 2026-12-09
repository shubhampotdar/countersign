/**
 * Editing a draft in the browser: cells and rows of a workbook, or the
 * wording of a document's paragraphs. Saving sends the edits to the server,
 * which applies them to the file and adds a new draft version.
 */
import { useEffect, useMemo, useRef, useState, type ReactElement } from 'react';
import { Link, useNavigate, useParams } from 'react-router-dom';
import { ArrowLeft, Info, Rows3, Save, Trash2, Undo2 } from 'lucide-react';
import type {
  CellEdit,
  CellModel,
  DocModel,
  SheetModel,
  WorkbookModel,
} from '../../engine/browser';
import type { DraftPageData, VersionModel } from '../../shared/api-types';
import { T } from '../../shared/glossary';
import { api, errorMessage, useApi } from '../api';
import { DocView } from '../components/doc-diff/DocView';
import { Grid, a1, cellKey, plainAxis, type Selection } from '../components/SheetGrid';
import { ErrorBox, Loading } from '../components/ui';
import { useCrumbs } from '../crumbs';
import { plural } from '../format';
import { useToast } from '../toast';

type RowEdit = Extract<CellEdit, { row: number }>;
/** Typed cell input by sheet name, then by cell key. */
type TypedCells = Readonly<Record<string, Readonly<Record<string, string>>>>;

/** Empty rows and columns past the used range, so there is room to type into. */
const EXTRA_ROWS = 5;
const EXTRA_COLS = 2;
/** Percentages are shown to six decimal places: enough for any typed rate, without float noise. */
const PERCENT_PRECISION = 1e6;
/** The date part of an ISO timestamp. */
const ISO_DATE_LENGTH = 10;

export function EditorPage(): ReactElement {
  const { id } = useParams();
  const { data: draft, error } = useApi<DraftPageData>(`/drafts/${id}`);
  const { data: view } = useApi<VersionModel>(draft ? `/versions/${draft.head.id}/view` : null);
  useCrumbs(
    draft
      ? [
          { label: draft.workspace.name, to: `/w/${draft.workspace.id}` },
          { label: draft.file.name, to: `/f/${draft.file.id}` },
          { label: `${T.draft}: ${draft.draft.name}`, to: `/d/${draft.draft.id}` },
          { label: 'Edit' },
        ]
      : null,
  );
  if (error) {
    return (
      <div className="page">
        <ErrorBox error={error} />
      </div>
    );
  }
  if (!draft || !view) {
    return (
      <div className="page">
        <Loading />
      </div>
    );
  }
  if (draft.draft.status !== 'active') {
    return (
      <div className="page">
        <ErrorBox error="This draft is no longer active." />
      </div>
    );
  }
  if (view.kind === 'xlsx') return <SheetEditor draft={draft} model={view.model} />;
  return <DocEditor draft={draft} model={view.model} />;
}

/** What to show in the formula bar for a cell: its formula, or its value as someone would type it. */
function rawInput(cell: CellModel | undefined): string {
  if (!cell) return '';
  if (cell.formula) return `=${cell.formula}`;
  const value = cell.value;
  if (value === null) return '';
  if (typeof value === 'object') {
    return 'date' in value ? value.date.slice(0, ISO_DATE_LENGTH) : value.error;
  }
  if (typeof value === 'number' && cell.numFmt?.includes('%')) {
    return `${Math.round(value * (100 * PERCENT_PRECISION)) / PERCENT_PRECISION}%`;
  }
  return String(value);
}

function parseCellKey(key: string): { r: number; c: number } {
  const [r, c] = key.split(':').map(Number);
  return { r, c };
}

/**
 * Where a row ends up when a row is inserted (delta 1) or deleted (delta -1)
 * at `at`, as Excel moves it; null for the deleted row itself.
 */
export function shiftedRow(row: number, at: number, delta: 1 | -1): number | null {
  if (delta === -1 && row === at) return null;
  // an insertion pushes the row at `at` down; a deletion pulls up the rows below it
  const firstMoved = delta === -1 ? at + 1 : at;
  return row >= firstMoved ? row + delta : row;
}

function shiftSheet(sheet: SheetModel, at: number, delta: 1 | -1): SheetModel {
  const cells: Record<string, CellModel> = {};
  for (const cell of Object.values(sheet.cells)) {
    const row = shiftedRow(cell.r, at, delta);
    if (row !== null) cells[cellKey(row, cell.c)] = { ...cell, r: row };
  }
  return { ...sheet, cells, rowCount: sheet.rowCount + delta };
}

function shiftTyped(
  typed: Readonly<Record<string, string>>,
  at: number,
  delta: 1 | -1,
): Record<string, string> {
  const shifted: Record<string, string> = {};
  for (const [key, input] of Object.entries(typed)) {
    const { r, c } = parseCellKey(key);
    const row = shiftedRow(r, at, delta);
    if (row !== null) shifted[cellKey(row, c)] = input;
  }
  return shifted;
}

/** The workbook's sheets as editable copies, so edits never touch the fetched model. */
function copySheets(model: WorkbookModel): SheetModel[] {
  return model.sheets.map((sheet) => ({ ...sheet, cells: { ...sheet.cells } }));
}

function cellEdits(typed: TypedCells, rowEdits: RowEdit[]): CellEdit[] {
  const edits: CellEdit[] = [...rowEdits];
  for (const [sheet, cells] of Object.entries(typed)) {
    for (const [key, input] of Object.entries(cells)) {
      const { r, c } = parseCellKey(key);
      edits.push({ kind: 'set', sheet, addr: a1(r, c), input });
    }
  }
  return edits;
}

function SheetEditor({
  draft,
  model,
}: {
  draft: DraftPageData;
  model: WorkbookModel;
}): ReactElement {
  const navigate = useNavigate();
  const toast = useToast();
  const [sheets, setSheets] = useState<SheetModel[]>(() => copySheets(model));
  const [sheetIndex, setSheetIndex] = useState(0);
  const [selected, setSelected] = useState<Selection | null>(null);
  const [typed, setTyped] = useState<TypedCells>({});
  const [rowEdits, setRowEdits] = useState<RowEdit[]>([]);
  const [text, setText] = useState('');
  const [message, setMessage] = useState('');
  const [busy, setBusy] = useState(false);
  const inputRef = useRef<HTMLInputElement>(null);
  const sheet = sheets[sheetIndex];
  const sheetTyped = typed[sheet.name];
  const editedMap = useMemo(() => new Map(Object.entries(sheetTyped ?? {})), [sheetTyped]);
  const editCount =
    Object.values(typed).reduce((n, cells) => n + Object.keys(cells).length, 0) + rowEdits.length;

  // a newly selected cell is ready to type into
  useEffect(() => {
    if (selected) inputRef.current?.focus();
  }, [selected]);

  const inputFor = (r: number, c: number): string => {
    const key = cellKey(r, c);
    return sheetTyped?.[key] ?? rawInput(sheet.cells[key]);
  };
  const selectCell = (selection: Selection): void => {
    setSelected(selection);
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
    // like Excel, Enter moves to the cell below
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
  const save = async (): Promise<void> => {
    setBusy(true);
    try {
      await api(`/drafts/${draft.draft.id}/edits`, {
        body: { edits: cellEdits(typed, rowEdits), message },
      });
      toast('ok', 'Saved as a new draft version');
      navigate(`/d/${draft.draft.id}`);
    } catch (e) {
      toast('error', errorMessage(e));
      setBusy(false);
    }
  };
  const editing = draft.head.draft_id
    ? `draft version ${draft.head.number}`
    : `Main version ${draft.head.number} (no draft versions yet)`;

  return (
    <div className="page wide">
      <div className="ph" style={{ marginBottom: 12 }}>
        <div className="grow">
          <h1>Edit in browser</h1>
          <div className="sub">
            <Link to={`/d/${draft.draft.id}`}>
              <ArrowLeft size={13} /> {draft.draft.name}
            </Link>{' '}
            · editing {editing} of {draft.file.name}
          </div>
        </div>
        <div className="actions" style={{ alignItems: 'center' }}>
          <input
            className="input"
            style={{ width: 320 }}
            placeholder="Describe your change (optional)"
            aria-label="Describe your change"
            value={message}
            onChange={(e) => setMessage(e.target.value)}
            data-testid="edit-message"
          />
          <button type="button" className="btn" disabled={!editCount} onClick={discard}>
            <Undo2 size={15} /> Discard
          </button>
          <button
            type="button"
            className="btn primary"
            disabled={!editCount || busy}
            onClick={save}
            data-testid="save-edits"
          >
            <Save size={15} />{' '}
            {busy
              ? 'Saving…'
              : `Save ${editCount ? plural(editCount, 'change') : ''} as new version`}
          </button>
        </div>
      </div>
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
          <div className="formula-bar">
            <span className="addr">{selected ? a1(selected.r, selected.c) : '—'}</span>
            <input
              ref={inputRef}
              className="input"
              disabled={!selected}
              value={text}
              aria-label="Cell value or formula"
              onChange={(e) => setText(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === 'Enter') {
                  e.preventDefault();
                  commit(true);
                }
                if (e.key === 'Escape' && selected) setText(inputFor(selected.r, selected.c));
              }}
              placeholder={selected ? 'Value or =formula, then Enter' : 'Select a cell'}
              data-testid="formula-input"
            />
            <button
              type="button"
              className="btn sm"
              disabled={!selected}
              onClick={() => commit(false)}
              data-testid="apply-cell"
            >
              Apply
            </button>
            <span style={{ width: 1, height: 24, background: 'var(--border)' }} />
            <button
              type="button"
              className="btn sm"
              disabled={!selected}
              onClick={() => {
                if (selected) shiftRows(selected.r, 1);
              }}
              title="Insert a row above the selected cell"
              data-testid="insert-row"
            >
              <Rows3 size={13} /> Insert row
            </button>
            <button
              type="button"
              className="btn sm"
              disabled={!selected}
              onClick={() => {
                if (selected) shiftRows(selected.r, -1);
              }}
              title="Delete the selected row"
            >
              <Trash2 size={13} /> Delete row
            </button>
          </div>
          <Grid
            rows={plainAxis(sheet.rowCount, EXTRA_ROWS)}
            cols={plainAxis(sheet.colCount, EXTRA_COLS)}
            before={sheet}
            after={sheet}
            selected={selected}
            onSelect={selectCell}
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

function DocEditor({ draft, model }: { draft: DraftPageData; model: DocModel }): ReactElement {
  const navigate = useNavigate();
  const toast = useToast();
  const [selected, setSelected] = useState<number | null>(null);
  const [edits, setEdits] = useState<ReadonlyMap<number, string>>(() => new Map());
  const [message, setMessage] = useState('');
  const [busy, setBusy] = useState(false);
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
  const save = async (): Promise<void> => {
    setBusy(true);
    try {
      await api(`/drafts/${draft.draft.id}/doc-edits`, {
        body: { blocks: [...edits.entries()].map(([index, text]) => ({ index, text })), message },
      });
      toast('ok', 'Saved as a new draft version');
      navigate(`/d/${draft.draft.id}`);
    } catch (e) {
      toast('error', errorMessage(e));
      setBusy(false);
    }
  };
  return (
    <div className="page wide">
      <div className="ph" style={{ marginBottom: 12 }}>
        <div className="grow">
          <h1>Edit in browser</h1>
          <div className="sub">
            <Link to={`/d/${draft.draft.id}`}>
              <ArrowLeft size={13} /> {draft.draft.name}
            </Link>{' '}
            · {draft.file.name}
          </div>
        </div>
        <div className="actions" style={{ alignItems: 'center' }}>
          <input
            className="input"
            style={{ width: 320 }}
            placeholder="Describe your change (optional)"
            aria-label="Describe your change"
            value={message}
            onChange={(e) => setMessage(e.target.value)}
          />
          <button
            type="button"
            className="btn primary"
            disabled={!edits.size || busy}
            onClick={save}
            data-testid="save-doc-edits"
          >
            <Save size={15} /> Save {edits.size ? plural(edits.size, 'paragraph') : ''} as new
            version
          </button>
        </div>
      </div>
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
