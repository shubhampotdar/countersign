// @vitest-environment jsdom
/**
 * Each drawn cell is memoised, so typing in the formula bar or picking a cell redraws only the
 * cells that changed, not the whole sheet (review of B1).
 */
import { fireEvent, render, screen } from '@testing-library/react';
import { memo, type ComponentProps, type ReactElement } from 'react';
import { MemoryRouter } from 'react-router-dom';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import type { WorkbookModel } from '../../src/engine/browser';
import type { DraftPageData } from '../../src/shared/api/drafts';
import type * as GridCellModule from '../../src/web/components/sheet-grid/GridCell';
import { WorkbookPreview } from '../../src/web/components/version-preview/WorkbookPreview';
import { SheetEditor } from '../../src/web/pages/editor/SheetEditor';
import { SessionProvider } from '../../src/web/session';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi } from './fake-api';
import { drawnCell, layOutGrids } from './grid-layout';

const counter = vi.hoisted(() => ({ renders: 0 }));

vi.mock('../../src/web/components/sheet-grid/GridCell', async (load) => {
  const real = await load<typeof GridCellModule>();
  const Drawn = real.GridCell.type;
  type Props = ComponentProps<typeof Drawn>;
  return {
    ...real,
    // the same cell, memoised the same way (shallowly), counted each time it draws
    GridCell: memo(function CountedCell(props: Props): ReactElement {
      counter.renders += 1;
      return Drawn(props) as ReactElement;
    }),
  };
});

const MODEL: WorkbookModel = {
  sheets: [
    {
      name: 'Inputs',
      rowCount: 10,
      colCount: 4,
      cells: { '1:1': { r: 1, c: 1, value: 5, text: '5' } },
    },
  ],
};
const DRAFT = {
  draft: { id: 3, name: 'Rate case' },
  file: { id: 1, name: 'Model.xlsx', kind: 'xlsx' },
  head: { id: 2, draftId: null, number: 2 },
} as unknown as DraftPageData;

layOutGrids({ viewPx: 400, rows: 15 });
const cell = drawnCell;

beforeEach(() => {
  fakeApi({});
  counter.renders = 0;
});

describe('redrawing cells', () => {
  it('redraws no cell for a keystroke in the formula bar', () => {
    render(
      <MemoryRouter>
        <ToastProvider>
          <SessionProvider userId="priya" account={null}>
            <SheetEditor
              draft={DRAFT}
              version={DRAFT.head}
              model={MODEL}
              onSavedWithMore={() => undefined}
              onNotMade={() => undefined}
            />
          </SessionProvider>
        </ToastProvider>
      </MemoryRouter>,
    );
    fireEvent.click(cell(1, 1));
    const bar = screen.getByTestId('formula-input');
    counter.renders = 0;
    fireEvent.change(bar, { target: { value: '=1+1' } });
    expect(counter.renders).toBe(0);
  });

  it('redraws only the cells whose selection changed when picking a cell in a preview', () => {
    render(
      <MemoryRouter>
        <ToastProvider>
          <WorkbookPreview model={MODEL} versionId={1} fileId={1} blame={false} />
        </ToastProvider>
      </MemoryRouter>,
    );
    fireEvent.click(cell(1, 1));
    counter.renders = 0;
    fireEvent.click(cell(2, 2));
    // the cell left and the cell picked: each loses or gains the selection and the Tab stop
    expect(counter.renders).toBeLessThanOrEqual(2);
  });
});
