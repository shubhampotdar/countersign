// @vitest-environment jsdom
/**
 * A range of cells chosen and copied (fifteenth web look, after find in page): a sheet wider than
 * the grid draws only the columns in view, so the browser's own copy could never take a range
 * across the rest. Shift with an arrow key or a click widens the selection from where it was;
 * Ctrl or Cmd+C copies it as tab-separated text, as a spreadsheet takes it. Cells not loaded yet
 * are fetched first, and a range too large to copy at once is refused with what to do instead.
 */
import { act, fireEvent, render, screen, waitFor } from '@testing-library/react';
import { useState, type ReactElement } from 'react';
import { describe, expect, it, vi } from 'vitest';
import type { AxisEntry, CellModel, SheetModel } from '../../src/engine/browser';
import type { Selection } from '../../src/web/components/sheet-grid/addresses';
import { COPY_CELLS_MOST, Grid, type CopyCells } from '../../src/web/components/sheet-grid/Grid';
import type { Clip } from '../../src/web/components/sheet-grid/range';
import { drawnCell, layOutGrids } from './grid-layout';

const ROWS = 50;
const same = (n: number): AxisEntry => ({ old: n, new: n, status: 'same' });
const rows = Array.from({ length: ROWS }, (_, i) => same(i + 1));
const cols = [same(1), same(2), same(3)];
const text = (r: number, c: number): CellModel => ({
  r,
  c,
  value: `R${r}C${c}`,
  text: `R${r}C${c}`,
});

const AFTER: SheetModel = {
  name: 'Model',
  rowCount: ROWS,
  colCount: 3,
  cells: Object.fromEntries(
    [1, 2, 3].flatMap((r) => [1, 2, 3].map((c) => [`${r}:${c}`, text(r, c)])),
  ),
  colWidths: {},
  merges: [],
  notes: {},
  noteAuthors: {},
} as unknown as SheetModel;

function Harness({ copyCells }: { copyCells?: CopyCells }): ReactElement {
  const [selected, setSelected] = useState<Selection | null>(null);
  return (
    <Grid
      rows={rows}
      cols={cols}
      after={AFTER}
      selected={selected}
      onSelect={setSelected}
      copyCells={copyCells}
      testId="grid"
    />
  );
}

layOutGrids({ viewPx: 400, rows: ROWS });

/** What a copy event put on the clipboard (its text, and every type), and whether the browser's own copy was stopped. */
function copyFrom(el: HTMLElement): {
  put: string | undefined;
  types: Record<string, string>;
  stopped: boolean;
} {
  const types: Record<string, string> = {};
  const event = new Event('copy', { bubbles: true, cancelable: true });
  Object.assign(event, {
    clipboardData: { setData: (type: string, value: string) => (types[type] = value) },
  });
  act(() => {
    el.dispatchEvent(event);
  });
  return { put: types['text/plain'], types, stopped: event.defaultPrevented };
}

/** A copy whose cells could not be had. */
const busy: CopyCells = () => Promise.reject(new Error('The server is busy.'));

const selectedKeys = (): string[] =>
  [...document.querySelectorAll('td[aria-selected="true"]')].map(
    (td) => td.getAttribute('data-k') ?? '',
  );

/** A cell as the copied table marks a text cell. */
const td = (words: string): string => `<td style="mso-number-format:'\\@'">${words}</td>`;

/** Cells that can go only as plain text: one holds a tab. */
const plainOnly: CopyCells = () => ({ text: '"a\tb"\tc', html: null });

describe('a range of cells', () => {
  it('Shift with the arrow keys widens the selection from where it was; an arrow alone narrows it again', async () => {
    render(<Harness />);
    fireEvent.click(drawnCell(1, 1));
    act(() => drawnCell(1, 1).focus());
    fireEvent.keyDown(drawnCell(1, 1), { key: 'ArrowRight', shiftKey: true });
    await waitFor(() => expect(document.activeElement).toBe(drawnCell(1, 2)));
    fireEvent.keyDown(drawnCell(1, 2), { key: 'ArrowDown', shiftKey: true });
    await waitFor(() => expect(selectedKeys()).toHaveLength(4));
    expect(selectedKeys().toSorted()).toEqual(['new:1:1', 'new:1:2', 'new:2:1', 'new:2:2']);
    expect(screen.getByRole('grid').getAttribute('aria-multiselectable')).toBe('true');
    fireEvent.keyDown(drawnCell(2, 2), { key: 'ArrowDown' });
    await waitFor(() => expect(selectedKeys()).toEqual(['new:3:2']));
  });

  it('Shift with a click widens it from the cell selected', async () => {
    render(<Harness />);
    fireEvent.click(drawnCell(1, 1));
    fireEvent.click(drawnCell(3, 3), { shiftKey: true });
    await waitFor(() => expect(selectedKeys()).toHaveLength(9));
    fireEvent.click(drawnCell(2, 2));
    await waitFor(() => expect(selectedKeys()).toEqual(['new:2:2']));
  });

  it('copies as tab-separated rows, in place of the browser’s copy', async () => {
    render(<Harness />);
    fireEvent.click(drawnCell(1, 2));
    fireEvent.click(drawnCell(2, 3), { shiftKey: true });
    await waitFor(() => expect(selectedKeys()).toHaveLength(4));
    const { put, types, stopped } = copyFrom(drawnCell(2, 3));
    expect(put).toBe('R1C2\tR1C3\nR2C2\tR2C3');
    // and as a table, which a spreadsheet takes in preference to the text
    // (each a text cell, so marked as text: copy-as-text.test.ts has what each kind of cell becomes)
    expect(types['text/html']).toBe(
      `<table xmlns:x="urn:schemas-microsoft-com:office:excel"><tr>${td('R1C2')}${td('R1C3')}</tr><tr>${td('R2C2')}${td('R2C3')}</tr></table>`,
    );
    expect(stopped).toBe(true);
    expect(screen.getByTestId('copy-note').textContent).toBe('Copied 4 cells.');
  });

  it('says when the copy is plain text only, because a cell holds a tab (eighteenth look)', async () => {
    render(<Harness copyCells={plainOnly} />);
    fireEvent.click(drawnCell(1, 1));
    fireEvent.click(drawnCell(1, 2), { shiftKey: true });
    await waitFor(() => expect(selectedKeys()).toHaveLength(2));
    const { types } = copyFrom(drawnCell(1, 2));
    expect(Object.keys(types)).toEqual(['text/plain']);
    expect(screen.getByTestId('copy-note').textContent).toBe(
      'Copied 2 cells as plain text, because a cell holds a tab: numbers are written as stored, not as shown, and Excel may change values such as 00123.',
    );
  });

  it('cells not loaded yet are fetched first, then put on the clipboard', async () => {
    const writeText = vi.fn(async () => undefined);
    Object.defineProperty(navigator, 'clipboard', { configurable: true, value: { writeText } });
    const held = { give: (_clip: Clip): void => undefined };
    const copyCells: CopyCells = () => new Promise((done) => (held.give = done));
    try {
      render(<Harness copyCells={copyCells} />);
      fireEvent.click(drawnCell(1, 1));
      fireEvent.click(drawnCell(2, 2), { shiftKey: true });
      await waitFor(() => expect(selectedKeys()).toHaveLength(4));
      expect(copyFrom(drawnCell(2, 2)).stopped).toBe(true);
      expect(screen.getByTestId('copy-note').textContent).toBe('Getting the cells to copy…');
      await act(async () => held.give({ text: 'a\tb\nc\td', html: '<table></table>' }));
      await waitFor(() => expect(writeText).toHaveBeenCalledWith('a\tb\nc\td'));
      expect(screen.getByTestId('copy-note').textContent).toBe('Copied 4 cells.');
    } finally {
      Reflect.deleteProperty(navigator, 'clipboard');
    }
  });

  it('a range that could not be had says why, and copies nothing', async () => {
    render(<Harness copyCells={busy} />);
    fireEvent.click(drawnCell(1, 1));
    fireEvent.click(drawnCell(2, 2), { shiftKey: true });
    await waitFor(() => expect(selectedKeys()).toHaveLength(4));
    copyFrom(drawnCell(2, 2));
    await waitFor(() =>
      expect(screen.getByTestId('copy-note').textContent).toBe(
        'Nothing was copied: The server is busy.',
      ),
    );
  });

  it('a range too large to copy at once is refused before anything is fetched', async () => {
    const copyCells = vi.fn<CopyCells>(() => ({ text: '', html: '' }));
    const many = Array.from({ length: COPY_CELLS_MOST }, (_, i) => same(i + 1));
    function Big(): ReactElement {
      const [selected, setSelected] = useState<Selection | null>(null);
      return (
        <Grid
          rows={many}
          cols={[same(1), same(2)]}
          after={AFTER}
          selected={selected}
          onSelect={setSelected}
          copyCells={copyCells}
          testId="grid"
        />
      );
    }
    render(<Big />);
    fireEvent.click(drawnCell(1, 1));
    act(() => drawnCell(1, 1).focus());
    // to the last row, keeping the anchor: two columns of every row
    fireEvent.keyDown(drawnCell(1, 1), { key: 'ArrowRight', shiftKey: true });
    await waitFor(() => expect(document.activeElement).toBe(drawnCell(1, 2)));
    fireEvent.keyDown(drawnCell(1, 2), { key: 'End', ctrlKey: true, shiftKey: true });
    await waitFor(() => expect(selectedKeys().length).toBeGreaterThan(4));
    copyFrom(document.activeElement as HTMLElement);
    expect(screen.getByTestId('copy-note').textContent).toBe(
      `Too large to copy at once: ${(COPY_CELLS_MOST * 2).toLocaleString('en-US')} cells, at most ${COPY_CELLS_MOST.toLocaleString('en-US')}. Choose a smaller range.`,
    );
    expect(copyCells).not.toHaveBeenCalled();
  });

  it('text chosen with the mouse inside the grid is left to the browser’s copy', () => {
    render(<Harness />);
    fireEvent.click(drawnCell(1, 1));
    const chosen = document.createRange();
    chosen.selectNodeContents(drawnCell(1, 1));
    window.getSelection()?.removeAllRanges();
    window.getSelection()?.addRange(chosen);
    try {
      expect(copyFrom(drawnCell(1, 1)).stopped).toBe(false);
    } finally {
      window.getSelection()?.removeAllRanges();
    }
  });
});
