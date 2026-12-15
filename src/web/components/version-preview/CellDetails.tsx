/** One cell of a read-only workbook: its value and formula, who changed it, making it a key output. */
import { useRef, useState, type ReactElement } from 'react';
import { Gauge } from 'lucide-react';
import type { SheetModel } from '../../../engine/browser';
import { Blame } from '../Blame';
import { focusIfLost, takeLostFocus } from '../focus-landing';
import { a1, cellKey, type Selection } from '../sheet-grid/addresses';
import type { NewKeyOutput } from './preview';
import { BusyButton } from '../BusyButton';

/** A key output already on this file, to mark its cell. */
export interface OutputMarker {
  label: string;
  reading: { sheet: string; addr: string } | null;
}

export function CellDetails({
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
  onMakeOutput?: (output: NewKeyOutput) => Promise<boolean>;
  outputs?: OutputMarker[];
}): ReactElement {
  const cell = sheet.cells[cellKey(at.r, at.c)];
  const addr = a1(at.r, at.c);
  const existing = outputs?.find((o) => o.reading?.sheet === sheet.name && o.reading.addr === addr);
  let outputAction: ReactElement | null = null;
  if (existing) {
    outputAction = (
      // once made, this replaces the form: it takes the focus the form's button had
      <output
        className="tag ok"
        style={{ alignSelf: 'flex-start' }}
        ref={takeLostFocus}
        tabIndex={-1}
        aria-label={`Key output: ${existing.label}`}
      >
        Key output: {existing.label}
      </output>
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
  onSave: (label: string) => Promise<boolean>;
}): ReactElement {
  const [open, setOpen] = useState(false);
  if (!open) {
    return (
      <button
        type="button"
        className="btn sm"
        style={{ alignSelf: 'flex-start' }}
        // back after the form closes, with the focus its buttons had
        ref={takeLostFocus}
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
  onSave: (label: string) => Promise<boolean>;
  onClose: () => void;
}): ReactElement {
  const [label, setLabel] = useState(suggested);
  const [busy, setBusy] = useState(false);
  const field = useRef<HTMLInputElement>(null);
  const save = async (): Promise<void> => {
    setBusy(true);
    // the form stays open after a failure, so the label can be corrected: back in its field, as
    // the disabled button dropped focus
    if (await onSave(label)) onClose();
    else {
      setBusy(false);
      requestAnimationFrame(() => focusIfLost(field.current));
    }
  };
  return (
    <div className="valbox col" style={{ gap: 8 }}>
      <label className="field">
        Label
        <input
          // the form opens on request, so the field it is for takes the focus
          // oxlint-disable-next-line jsx-a11y/no-autofocus
          autoFocus
          className="input"
          ref={field}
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
        <BusyButton
          type="button"
          className="btn sm primary"
          busy={busy}
          disabled={!label.trim()}
          onClick={save}
          data-testid="save-output"
        >
          Add key output
        </BusyButton>
      </div>
    </div>
  );
}
