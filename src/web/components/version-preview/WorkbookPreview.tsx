/** A read-only workbook: one sheet at a time, and the details of the cell picked. */
import { useMemo, useState, type ReactElement } from 'react';
import type { WorkbookModel } from '../../../engine/browser';
import { plainAxis, type Selection } from '../sheet-grid/addresses';
import { Grid } from '../sheet-grid/Grid';
import { CellDetails, type OutputMarker } from './CellDetails';
import { PREVIEW_HEIGHT, useSelectionFor, type NewKeyOutput } from './preview';

/** A little room past the used range, as Excel shows, so the last row and column do not sit on the edge. */
const EXTRA_ROWS = 3;
const EXTRA_COLS = 1;

export function WorkbookPreview({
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
  onMakeOutput?: (output: NewKeyOutput) => Promise<boolean>;
  outputs?: OutputMarker[];
}): ReactElement {
  const [sheetIndex, setSheetIndex] = useState(0);
  const [selected, setSelected] = useSelectionFor<Selection>(versionId);
  // a version with fewer sheets than the last one shown starts on its first sheet
  const sheet = model.sheets[sheetIndex] ?? model.sheets[0];
  // the same axes while the sheet is the same, so picking a cell redraws only the cells it changes
  const rows = useMemo(() => plainAxis(sheet.rowCount, EXTRA_ROWS), [sheet.rowCount]);
  const cols = useMemo(() => plainAxis(sheet.colCount, EXTRA_COLS), [sheet.colCount]);
  return (
    <div className="diff-layout no-side" style={{ height: PREVIEW_HEIGHT }}>
      <div className="pane">
        <Grid
          rows={rows}
          cols={cols}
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
