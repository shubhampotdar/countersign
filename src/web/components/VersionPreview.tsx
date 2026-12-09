/** Read-only view of one version (a workbook or a document), with "last changed by" for versions on Main. */
import { useState, type ReactElement } from 'react';
import { Gauge } from 'lucide-react';
import type { DocModel, SheetModel, WorkbookModel } from '../../engine/browser';
import type { VersionModel } from '../../shared/api-types';
import { useApi } from '../api';
import { Blame } from './Blame';
import { DocView } from './doc-diff/DocView';
import { Grid, a1, cellKey, plainAxis, type Selection } from './SheetGrid';
import { ErrorBox, Loading, useFocusOnMount } from './ui';

/** A little room past the used range, as Excel shows, so the last row and column do not sit on the edge. */
const EXTRA_ROWS = 3;
const EXTRA_COLS = 1;
/** The preview fills the window below the page header and tabs. */
const PREVIEW_HEIGHT = 'calc(100vh - 250px)';

export interface NewKeyOutput {
  sheet: string;
  r: number;
  c: number;
  label: string;
}

interface OutputMarker {
  label: string;
  reading: { sheet: string; addr: string } | null;
}

export function VersionPreview({
  versionId,
  fileId,
  blame,
  onMakeOutput,
  outputs,
}: {
  versionId: number;
  fileId: number;
  blame: boolean;
  /** offer "make this a key output" for the selected cell */
  onMakeOutput?: (output: NewKeyOutput) => Promise<void>;
  outputs?: OutputMarker[];
}): ReactElement {
  const { data, error } = useApi<VersionModel>(`/versions/${versionId}/view`);
  if (error) return <ErrorBox error={error} />;
  if (!data) return <Loading />;
  if (data.kind === 'docx') {
    return <DocPreview model={data.model} versionId={versionId} fileId={fileId} blame={blame} />;
  }
  return (
    <WorkbookPreview
      model={data.model}
      versionId={versionId}
      fileId={fileId}
      blame={blame}
      onMakeOutput={onMakeOutput}
      outputs={outputs}
    />
  );
}

/**
 * A selection made in one version means nothing in another: forget it when
 * the version changes (during render, so the stale selection is never shown).
 */
function useSelectionFor<T>(versionId: number): [T | null, (selection: T | null) => void] {
  const [state, setState] = useState<{ versionId: number; selection: T | null }>({
    versionId,
    selection: null,
  });
  const selection = state.versionId === versionId ? state.selection : null;
  const select = (next: T | null): void => setState({ versionId, selection: next });
  return [selection, select];
}

function DocPreview({
  model,
  versionId,
  fileId,
  blame,
}: {
  model: DocModel;
  versionId: number;
  fileId: number;
  blame: boolean;
}): ReactElement {
  const [block, setBlock] = useSelectionFor<number>(versionId);
  return (
    <div className="doc-layout" style={{ height: PREVIEW_HEIGHT }}>
      <div className="pane">
        <DocView model={model} onSelect={setBlock} selected={block} />
      </div>
      <div className="pane">
        <div className="pane-h">Paragraph</div>
        <div className="pane-b inspector">
          {block === null ? (
            <div className="small muted">Click a paragraph to see who last changed it.</div>
          ) : (
            <>
              <div className="bold">Paragraph {block + 1}</div>
              <div className="valbox" style={{ fontFamily: 'Georgia, serif' }}>
                {model.blocks[block]?.text}
              </div>
              {blame ? <Blame fileId={fileId} target={{ block }} /> : null}
            </>
          )}
        </div>
      </div>
    </div>
  );
}

function WorkbookPreview({
  model,
  versionId,
  fileId,
  blame,
  onMakeOutput,
  outputs,
}: {
  model: WorkbookModel;
  versionId: number;
  fileId: number;
  blame: boolean;
  onMakeOutput?: (output: NewKeyOutput) => Promise<void>;
  outputs?: OutputMarker[];
}): ReactElement {
  const [sheetIndex, setSheetIndex] = useState(0);
  const [selected, setSelected] = useSelectionFor<Selection>(versionId);
  // a version with fewer sheets than the last one shown starts on its first sheet
  const sheet = model.sheets[sheetIndex] ?? model.sheets[0];
  return (
    <div className="diff-layout no-side" style={{ height: PREVIEW_HEIGHT }}>
      <div className="pane">
        <Grid
          rows={plainAxis(sheet.rowCount, EXTRA_ROWS)}
          cols={plainAxis(sheet.colCount, EXTRA_COLS)}
          before={sheet}
          after={sheet}
          selected={selected}
          onSelect={setSelected}
          testId="preview-grid"
        />
        <div className="sheet-tabs">
          {model.sheets.map((s, i) => (
            <button
              type="button"
              key={s.name}
              className={`sheet-tab ${s === sheet ? 'active' : ''}`}
              onClick={() => {
                setSheetIndex(i);
                setSelected(null);
              }}
            >
              {s.name}
            </button>
          ))}
        </div>
      </div>
      <div className="pane">
        <div className="pane-h">Cell</div>
        <div className="pane-b inspector">
          {selected ? (
            <CellDetails
              sheet={sheet}
              at={selected}
              fileId={fileId}
              blame={blame}
              onMakeOutput={onMakeOutput}
              outputs={outputs}
            />
          ) : (
            <div className="small muted">
              Click a cell to see its formula{blame ? ' and who last changed it' : ''}.
            </div>
          )}
        </div>
      </div>
    </div>
  );
}

function CellDetails({
  sheet,
  at,
  fileId,
  blame,
  onMakeOutput,
  outputs,
}: {
  sheet: SheetModel;
  at: Selection;
  fileId: number;
  blame: boolean;
  onMakeOutput?: (output: NewKeyOutput) => Promise<void>;
  outputs?: OutputMarker[];
}): ReactElement {
  const cell = sheet.cells[cellKey(at.r, at.c)];
  const addr = a1(at.r, at.c);
  const existing = outputs?.find((o) => o.reading?.sheet === sheet.name && o.reading.addr === addr);
  let outputAction: ReactElement | null = null;
  if (existing) {
    outputAction = (
      <div className="tag ok" style={{ alignSelf: 'flex-start' }}>
        Key output: {existing.label}
      </div>
    );
  } else if (onMakeOutput && cell) {
    outputAction = (
      <MakeOutput
        key={`${sheet.name}!${at.r}:${at.c}`}
        suggested={rowLabelOf(sheet, at.r)}
        onSave={(label) => onMakeOutput({ sheet: sheet.name, r: at.r, c: at.c, label })}
      />
    );
  }
  return (
    <>
      <div className="bold" style={{ fontSize: 15 }}>
        {sheet.name}!{addr}
      </div>
      <div className="valbox">
        <div className="v">{cell?.text || '(empty)'}</div>
        {cell?.formula ? <div className="f">={cell.formula}</div> : null}
      </div>
      {outputAction}
      {blame && cell ? (
        <Blame fileId={fileId} target={{ sheet: sheet.name, r: at.r, c: at.c }} />
      ) : null}
    </>
  );
}

/** The row's first text constant ("Net operating income"), to suggest as an output's label. */
function rowLabelOf(sheet: SheetModel, r: number): string {
  for (let c = 1; c <= sheet.colCount; c++) {
    const cell = sheet.cells[cellKey(r, c)];
    if (cell && !cell.formula && typeof cell.value === 'string' && cell.value.trim()) {
      return cell.value.trim();
    }
  }
  return '';
}

function MakeOutput({
  suggested,
  onSave,
}: {
  suggested: string;
  onSave: (label: string) => Promise<void>;
}): ReactElement {
  const [open, setOpen] = useState(false);
  if (!open) {
    return (
      <button
        type="button"
        className="btn sm"
        style={{ alignSelf: 'flex-start' }}
        onClick={() => setOpen(true)}
        data-testid="make-output"
      >
        <Gauge size={13} /> Make this a key output
      </button>
    );
  }
  return <MakeOutputForm suggested={suggested} onSave={onSave} onClose={() => setOpen(false)} />;
}

function MakeOutputForm({
  suggested,
  onSave,
  onClose,
}: {
  suggested: string;
  onSave: (label: string) => Promise<void>;
  onClose: () => void;
}): ReactElement {
  const [label, setLabel] = useState(suggested);
  const [busy, setBusy] = useState(false);
  const inputRef = useFocusOnMount<HTMLInputElement>();
  const save = async (): Promise<void> => {
    setBusy(true);
    try {
      await onSave(label);
      onClose();
    } finally {
      setBusy(false);
    }
  };
  return (
    <div className="valbox col" style={{ gap: 8 }}>
      <label className="field">
        Label
        <input
          ref={inputRef}
          className="input"
          value={label}
          onChange={(e) => setLabel(e.target.value)}
          data-testid="output-label"
        />
      </label>
      <div className="small muted">
        Key outputs are shown before and after on every draft and change request, and can trigger
        sign-off rules.
      </div>
      <div className="row">
        <span className="grow" />
        <button type="button" className="btn sm" onClick={onClose}>
          Cancel
        </button>
        <button
          type="button"
          className="btn sm primary"
          disabled={!label.trim() || busy}
          onClick={save}
          data-testid="save-output"
        >
          Add key output
        </button>
      </div>
    </div>
  );
}
