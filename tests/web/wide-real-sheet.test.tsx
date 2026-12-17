// @vitest-environment jsdom
/**
 * The windowed grid (R5) on real workbooks, not made-up ones: "Monthly CF" in the Bayview model the
 * app ships as its example, 121 columns wide in two versions with over a thousand changed cells,
 * draws only the columns in view yet reaches every one of them; and the widest sheet of the real
 * test files, 38 columns, is narrow enough to be drawn whole, as before.
 */
import { act, fireEvent, render, screen, within } from '@testing-library/react';
import { readFileSync } from 'node:fs';
import { MemoryRouter } from 'react-router-dom';
import { beforeAll, describe, expect, it } from 'vitest';
import type { CellChange, WorkbookModel } from '../../src/engine/browser';
import type { WorkbookDiff } from '../../src/shared/api/engine';
import { diffWorkbooks } from '../../src/engine/xlsx/diff';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { WINDOW_COLUMNS_FROM } from '../../src/web/components/sheet-grid/Grid';
import { XlsxDiffView } from '../../src/web/components/xlsx-diff/XlsxDiffView';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi } from './fake-api';
import { drawnCell, layOutGrids } from './grid-layout';
import { until } from './page-clock';

const WIDE = 'Monthly CF';
const NARROW = 'EverythingTests';

interface Compared {
  before: WorkbookModel;
  after: WorkbookModel;
  diff: WorkbookDiff;
}

async function compare(beforePath: string, afterPath: string): Promise<Compared> {
  const before = await parseXlsx(readFileSync(beforePath));
  const after = await parseXlsx(readFileSync(afterPath));
  // as the page gets it: sent by the server as JSON
  const diff = JSON.parse(JSON.stringify(diffWorkbooks(before, after))) as WorkbookDiff;
  return { before, after, diff };
}

let bayview: Compared;
let everything: Compared;
beforeAll(async () => {
  bayview = await compare(
    'examples/Bayview Portfolio Model - IC memo.xlsx',
    'examples/Bayview Portfolio Model - IC refresh.xlsx',
  );
  // the file against itself: only how it is drawn is looked at
  const real = 'tests/fixtures/real/xlsx/FormulaEvalTestData_Copy.xlsx';
  everything = await compare(real, real);
});

layOutGrids({ viewPx: 400, rows: 1600 });

function show(compared: Compared, sheet: string, initialFocus?: CellChange): void {
  fakeApi({});
  render(
    <MemoryRouter>
      <ToastProvider>
        <XlsxDiffView
          diff={compared.diff}
          before={compared.before}
          after={compared.after}
          initialFocus={initialFocus ? { sheet, r: initialFocus.newR, c: initialFocus.newC } : null}
        />
      </ToastProvider>
    </MemoryRouter>,
  );
  if (!initialFocus) fireEvent.click(screen.getByTestId(`sheet-tab-${sheet}`));
}

/** The later version's grid, and how many of its columns are drawn. */
function laterGrid(): HTMLElement {
  const grids = screen.getAllByRole('grid');
  const later = grids.find((grid) => grid.querySelector('td[data-k^="new:"]'));
  if (!later) throw new Error('no grid of the later version');
  return later;
}
const columnsDrawn = (): number =>
  within(laterGrid())
    .getAllByRole('columnheader')
    .filter((th) => th.getAttribute('scope') === 'col').length;

function sheetOf(model: WorkbookModel, name: string): WorkbookModel['sheets'][number] {
  const sheet = model.sheets.find((s) => s.name === name);
  if (!sheet) throw new Error(`no sheet ${name}`);
  return sheet;
}

describe('a real sheet 121 columns wide', () => {
  it('is wide enough to be drawn in windows', () => {
    expect(sheetOf(bayview.after, WIDE).colCount).toBe(121);
    expect(121).toBeGreaterThan(WINDOW_COLUMNS_FROM);
  });

  it('draws only the columns in view, and still says how many there are', async () => {
    show(bayview, WIDE);
    await until(() => document.querySelector('td[data-k="new:5:1"]') !== null);
    expect(laterGrid().getAttribute('aria-colcount')).toBe('122');
    expect(columnsDrawn()).toBeGreaterThan(0);
    expect(columnsDrawn()).toBeLessThan(60);
  });

  it('reaches the last column with End, showing what the sheet holds there', async () => {
    show(bayview, WIDE);
    await until(() => document.querySelector('td[data-k="new:5:1"]') !== null);
    act(() => drawnCell(5, 1).focus());
    fireEvent.keyDown(drawnCell(5, 1), { key: 'End' });
    await until(() => document.activeElement === document.querySelector('td[data-k="new:5:121"]'));
    expect(drawnCell(5, 121).getAttribute('aria-colindex')).toBe('122');
    expect(drawnCell(5, 121).textContent).toContain(
      sheetOf(bayview.after, WIDE).cells['5:121'].text,
    );
  });

  it('arrives at a change far across (from a link), drawn and selected', async () => {
    const sheet = bayview.diff.sheets.find((s) => s.newName === WIDE);
    const far = sheet?.changes.find((change) => change.newC > 100);
    if (!far) throw new Error('no change past column 100');
    show(bayview, WIDE, far);
    const at = `td[data-k="new:${far.newR}:${far.newC}"]`;
    await until(() => document.querySelector(at)?.getAttribute('aria-selected') === 'true');
    expect(columnsDrawn()).toBeLessThan(60);
  });
});

describe('the widest sheet of the real test files', () => {
  it('is drawn whole: every column, as a narrow sheet always was', async () => {
    const columns = sheetOf(everything.after, NARROW).colCount;
    expect(columns).toBeLessThan(WINDOW_COLUMNS_FROM);
    show(everything, NARROW);
    await until(() => document.querySelector('td[data-k^="new:1:"]') !== null);
    expect(columnsDrawn()).toBe(columns);
  });
});
