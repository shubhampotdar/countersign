// @vitest-environment jsdom
/**
 * What is typed in the formula bar is kept when the person moves on, as Excel keeps it: by leaving
 * the bar, picking another cell, or pressing Save, as well as by Enter. Escape still puts back what
 * the cell held. Nothing typed is dropped while the editor says it saved.
 */
import { act, fireEvent, render, screen } from '@testing-library/react';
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
    { name: 'Other', rowCount: 4, colCount: 4, cells: {} },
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

async function openEditor(): Promise<FakeCall[]> {
  const api = fakeApi({
    '/instance': INSTANCE,
    '/me': PRIYA,
    '/bootstrap': bootstrap,
    [`/drafts/${DRAFT_ID}`]: { ...draft, file: { ...draft.file, kind: 'xlsx' }, access: MAY_EDIT },
    [`/versions/${draft.head.id}/view`]: { kind: 'xlsx', version: draft.head, model: BOOK },
    [`/drafts/${DRAFT_ID}/edits`]: { ...draft.head, id: draft.head.id + 1 },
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
});
