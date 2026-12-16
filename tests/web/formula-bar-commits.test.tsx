// @vitest-environment jsdom
/**
 * What is typed in the formula bar is kept when the person moves on, as Excel keeps it: by leaving
 * the bar, picking another cell, or pressing Save, as well as by Enter. Escape still puts back what
 * the cell held. Nothing typed is dropped while the editor says it saved.
 */
import { act, cleanup, fireEvent, render, screen } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { beforeEach, describe, expect, it } from 'vitest';
import type { WorkbookModel } from '../../src/engine/browser';
import { App } from '../../src/web/App';
import { keepFor } from '../../src/web/kept';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import draft from './fixtures/drafts-5.json';
import { drawnCell, layOutGrids } from './grid-layout';
import { INSTANCE, PRIYA } from './instances';
import { freshTab } from './storage-modes';
import { readKeptEdits } from '../../src/web/pages/editor/kept-edits';

const MAY_EDIT = {
  role: 'owner',
  actions: ['read', 'comment', 'review', 'contribute', 'merge', 'manage', 'administer'],
  refusals: {},
};
const DRAFT_ID = draft.draft.id;
const BOOK: WorkbookModel = {
  sheets: [
    {
      name: 'Inputs',
      rowCount: 10,
      colCount: 4,
      cells: { '1:1': { r: 1, c: 1, value: 1100, text: '1100' } },
    },
    // A1:C1 merged: only A1 holds a value, as in Excel
    { name: 'Other', rowCount: 4, colCount: 4, cells: {}, merges: ['A1:C1'] },
  ],
};

layOutGrids({ viewPx: 400, rows: 15 });
beforeEach(() => {
  freshTab();
  keepFor(PRIYA.id);
});

const realSetTimeout = globalThis.setTimeout;
async function until(seen: () => boolean): Promise<void> {
  for (let step = 0; step < 300 && !seen(); step += 1) {
    await act(async () => {
      await new Promise((resolve) => {
        realSetTimeout(resolve, 10);
      });
    });
  }
}

async function openEditor(
  saveAnswer: unknown = { ...draft.head, id: draft.head.id + 1 },
): Promise<FakeCall[]> {
  const api = fakeApi({
    '/instance': INSTANCE,
    '/me': PRIYA,
    '/bootstrap': bootstrap,
    [`/drafts/${DRAFT_ID}`]: { ...draft, file: { ...draft.file, kind: 'xlsx' }, access: MAY_EDIT },
    [`/versions/${draft.head.id}/view`]: { kind: 'xlsx', version: draft.head, model: BOOK },
    [`/drafts/${DRAFT_ID}/edits`]: saveAnswer,
  });
  render(
    <MemoryRouter initialEntries={[`/d/${DRAFT_ID}/edit`]}>
      <ToastProvider>
        <App />
      </ToastProvider>
    </MemoryRouter>,
  );
  await until(() => screen.queryByTestId('formula-input') !== null);
  return api.calls;
}

const bar = (): HTMLInputElement => screen.getByTestId('formula-input');
const saveButton = (): HTMLButtonElement => screen.getByTestId('save-edits');

/** Types into the bar for a cell, without Enter. */
function typeOnly(r: number, c: number, text: string): void {
  fireEvent.click(drawnCell(r, c));
  fireEvent.change(bar(), { target: { value: text } });
}

/** A save's answer that waits until the test gives it. */
function heldAnswer(): { held: Promise<unknown>; answer: (value: unknown) => void } {
  let answer: ((value: unknown) => void) | null = null;
  const held = new Promise((resolve) => {
    answer = resolve;
  });
  return { held, answer: (value) => answer?.(value) };
}

function sentEdits(calls: FakeCall[]): string[][] {
  const save = calls.find((c) => c.method === 'POST' && c.path.endsWith('/edits'));
  const body = save?.body as { edits: { addr: string; input: string }[] } | undefined;
  return (body?.edits ?? []).map((e) => [e.addr, e.input]);
}

describe('the formula bar keeps what was typed when the person moves on', () => {
  it('Save without Enter sends what is in the bar', async () => {
    const calls = await openEditor();
    typeOnly(2, 2, '22222');
    expect(saveButton().disabled).toBe(false);
    fireEvent.click(saveButton());
    await until(() => sentEdits(calls).length > 0);
    expect(sentEdits(calls)).toEqual([['B2', '22222']]);
  });

  it('picking another cell keeps it in the one left', async () => {
    const calls = await openEditor();
    typeOnly(2, 2, '333');
    fireEvent.click(drawnCell(4, 2));
    expect(saveButton().textContent).toContain('1 change');
    fireEvent.click(saveButton());
    await until(() => sentEdits(calls).length > 0);
    expect(sentEdits(calls)).toEqual([['B2', '333']]);
  });

  it('leaving the bar keeps it', async () => {
    await openEditor();
    typeOnly(2, 2, '444');
    fireEvent.blur(bar());
    expect(saveButton().textContent).toContain('1 change');
  });

  it('another sheet keeps it on the sheet left', async () => {
    const calls = await openEditor();
    typeOnly(2, 2, '555');
    fireEvent.click(screen.getByRole('button', { name: /Other/ }));
    fireEvent.click(saveButton());
    await until(() => sentEdits(calls).length > 0);
    expect(sentEdits(calls)).toEqual([['B2', '555']]);
  });

  it('Escape puts back what the cell held, and nothing is kept', async () => {
    await openEditor();
    typeOnly(1, 1, '999');
    fireEvent.keyDown(bar(), { key: 'Escape' });
    expect(bar().value).toBe('1100');
    fireEvent.blur(bar());
    fireEvent.click(drawnCell(3, 3));
    expect(saveButton().textContent).not.toMatch(/\d+ change/);
  });

  it('after Discard, the bar shows what the selected cell holds again', async () => {
    await openEditor();
    fireEvent.click(drawnCell(1, 1));
    fireEvent.change(bar(), { target: { value: '7777' } });
    fireEvent.keyDown(bar(), { key: 'Enter' });
    fireEvent.click(drawnCell(1, 1));
    expect(bar().value).toBe('7777');
    fireEvent.click(screen.getByRole('button', { name: /Discard/ }));
    expect(bar().value).toBe('1100');
  });

  it('a reload keeps what is in the bar, not only what was entered', async () => {
    await openEditor();
    typeOnly(2, 2, '1');
    fireEvent.keyDown(bar(), { key: 'Enter' });
    typeOnly(4, 2, '2');
    const kept = readKeptEdits<{ typed: Record<string, Record<string, string>> }>(DRAFT_ID, 'xlsx');
    expect(kept?.edits.typed.Inputs).toEqual({ '2:2': '1', '4:2': '2' });
    cleanup();
    await openEditor();
    expect(saveButton().textContent).toContain('2 changes');
  });

  it('typed in another cell while a save is held: kept, and never said to be saved', async () => {
    const { held, answer } = heldAnswer();
    const calls = await openEditor(() => held);
    typeOnly(2, 2, '1');
    fireEvent.click(saveButton());
    await until(() => sentEdits(calls).length > 0);
    typeOnly(4, 2, '2');
    answer({ ...draft.head, id: draft.head.id + 1 });
    await until(
      () =>
        screen.queryByText(/Saved as a new draft version/) !== null ||
        readKeptEdits(DRAFT_ID, 'xlsx')?.openedOn === draft.head.id + 1,
    );
    expect(screen.queryByText(/Saved as a new draft version/)).toBeNull();
    const kept = readKeptEdits<{ typed: Record<string, Record<string, string>> }>(DRAFT_ID, 'xlsx');
    expect(kept?.edits.typed.Inputs).toEqual({ '4:2': '2' });
  });

  it('Discard after Insert row: the bar shows the cell as it was, and nothing is left to save', async () => {
    await openEditor();
    fireEvent.click(drawnCell(1, 1));
    fireEvent.click(screen.getByTestId('insert-row'));
    // the inserted row pushed 1100 down to A2; A2 is selected while that holds
    fireEvent.click(drawnCell(2, 1));
    expect(bar().value).toBe('1100');
    fireEvent.click(screen.getByRole('button', { name: /Discard/ }));
    // with the row taken back, A2 is empty again: the bar must not keep what the shift put there
    expect(bar().value).toBe('');
    expect(saveButton().textContent).not.toMatch(/\d+ change/);
    expect(readKeptEdits(DRAFT_ID, 'xlsx')).toBeNull();
  });

  it('Discard takes back what is only in the bar too', async () => {
    await openEditor();
    typeOnly(1, 1, '8888');
    const discard = screen.getByRole('button', { name: /Discard/ });
    expect(discard.hasAttribute('disabled')).toBe(false);
    fireEvent.click(discard);
    expect(bar().value).toBe('1100');
    expect(readKeptEdits(DRAFT_ID, 'xlsx')).toBeNull();
  });

  it('another sheet: the bar is empty, not the sheet left’s text', async () => {
    await openEditor();
    typeOnly(2, 2, '555');
    fireEvent.click(screen.getByRole('button', { name: /Other/ }));
    expect(bar().value).toBe('');
  });

  it('Enter while an input method is composing does not enter the cell', async () => {
    await openEditor();
    typeOnly(2, 2, 'にほ');
    fireEvent.keyDown(bar(), { key: 'Enter', isComposing: true });
    expect(screen.getByTestId('formula-bar-addr').textContent).toBe('B2');
    fireEvent.keyDown(bar(), { key: 'Enter' });
    expect(screen.getByTestId('formula-bar-addr').textContent).toBe('B3');
  });
});

/** Pastes text into the bar, as the clipboard gives it. */
function paste(text: string): void {
  fireEvent.paste(bar(), { clipboardData: { getData: () => text } });
}

describe('a block pasted into the bar (copied from a spreadsheet: tabs and lines)', () => {
  it('is spread across the cells from the selected one, as Excel spreads it, and says so', async () => {
    const calls = await openEditor();
    fireEvent.click(drawnCell(2, 2));
    paste('1\t2\n3\t4\n');
    expect(bar().value).toBe('1');
    expect(screen.getByTestId('pasted-block').textContent).toBe('Pasted 4 cells into B2:C3.');
    fireEvent.click(saveButton());
    await until(() => sentEdits(calls).length > 0);
    expect(sentEdits(calls).toSorted()).toEqual([
      ['B2', '1'],
      ['B3', '3'],
      ['C2', '2'],
      ['C3', '4'],
    ]);
  });

  it('past the last column the grid offers is refused, with why, and nothing is typed', async () => {
    await openEditor();
    fireEvent.click(drawnCell(2, 4));
    paste('1\t2\t3\t4');
    expect(bar().value).toBe('');
    expect(screen.getByTestId('pasted-block').textContent).toBe(
      'Not pasted: 4 columns from D2 go past the last column shown, F. Pick a cell further left.',
    );
    expect(saveButton().disabled).toBe(true);
  });

  it('into the empty columns the grid offers past the used range, as typing there is', async () => {
    await openEditor();
    fireEvent.click(drawnCell(6, 3));
    paste('1\t2\t3');
    expect(screen.getByTestId('pasted-block').textContent).toBe('Pasted 3 cells into C6:E6.');
  });

  it('over merged cells is refused, naming every cell inside them, and nothing is typed', async () => {
    await openEditor();
    fireEvent.click(screen.getByRole('button', { name: /Other/ }));
    fireEvent.click(drawnCell(1, 1));
    paste('1\t2\t3');
    expect(screen.getByTestId('pasted-block').textContent).toBe(
      'Not pasted: B1 and C1 are inside merged cells (A1:C1), where only the first cell holds a value. Pick a cell clear of them.',
    );
    expect(bar().value).toBe('');
    expect(saveButton().disabled).toBe(true);
  });
});
