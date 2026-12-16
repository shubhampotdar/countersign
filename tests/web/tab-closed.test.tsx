// @vitest-environment jsdom
/**
 * Closing the tab loses nothing typed. While the editor holds unsaved edits, or the merge page
 * holds decisions not yet merged, leaving the page asks first; and both are kept past the tab, for
 * the person who made them, so opening the page again finds them, with a line saying so. Saving,
 * merging, discarding or signing out lets them go.
 */
import { act, cleanup, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { beforeEach, describe, expect, it } from 'vitest';
import type { WorkbookModel } from '../../src/engine/browser';
import type { MergeConflict } from '../../src/shared/api/engine';
import { App } from '../../src/web/App';
import { keepFor, readKept, KEPT } from '../../src/web/kept';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import crFixture from './fixtures/change-requests-5.json';
import draft from './fixtures/drafts-5.json';
import { drawnCell, layOutGrids } from './grid-layout';
import { INSTANCE, PRIYA } from './instances';
import { previewAnswer } from './merge-preview-answer';
import { closeTab, freshTab } from './storage-modes';

const OWNER = {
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
  ],
};
const CONFLICT: MergeConflict = {
  id: 'cell|Inputs|B4',
  kind: 'cell',
  sheet: 'Inputs',
  location: 'B4',
  description: 'Both changed B4.',
  base: { exists: true, text: '1' },
  main: { exists: true, text: '2' },
  branch: { exists: true, text: '3' },
  options: [],
  allowCustom: true,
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

/** Whether leaving the page now would ask first, as the browser asks when a page holds it. */
function leavingAsks(): boolean {
  const event = new Event('beforeunload', { cancelable: true });
  window.dispatchEvent(event);
  return event.defaultPrevented;
}

function openEditor(): FakeCall[] {
  const api = fakeApi({
    '/instance': INSTANCE,
    '/me': PRIYA,
    '/bootstrap': bootstrap,
    [`/drafts/${DRAFT_ID}`]: { ...draft, file: { ...draft.file, kind: 'xlsx' }, access: OWNER },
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
  return api.calls;
}

function openMerge(): FakeCall[] {
  const api = fakeApi({
    '/instance': INSTANCE,
    '/me': PRIYA,
    '/bootstrap': bootstrap,
    '/change-requests/5': { ...crFixture, access: OWNER },
    '/change-requests/5/merge-preview': previewAnswer({
      mainVersionId: 50,
      draftVersionId: 60,
      mainMoved: true,
      checkingMergedFile: false,
      conflicts: [CONFLICT],
      unresolved: 1,
      stats: null,
      notCarried: null,
      impact: null,
      writer: null,
      interactions: null,
      blockers: [],
      approvals: 1,
      required: 1,
      rule: null,
      notices: [],
    }),
    '/change-requests/5/merge': { ...crFixture.main, id: 52, number: 4 },
  });
  render(
    <MemoryRouter initialEntries={['/cr/5/merge']}>
      <ToastProvider>
        <App />
      </ToastProvider>
    </MemoryRouter>,
  );
  return api.calls;
}

describe('the editor, with unsaved edits', () => {
  it('asks before the page is left, and not once nothing is unsaved', async () => {
    openEditor();
    await until(() => screen.queryByTestId('formula-input') !== null);
    expect(leavingAsks()).toBe(false);
    fireEvent.click(drawnCell(1, 1));
    fireEvent.change(screen.getByTestId('formula-input'), { target: { value: '4242' } });
    fireEvent.keyDown(screen.getByTestId('formula-input'), { key: 'Enter' });
    expect(leavingAsks()).toBe(true);
    fireEvent.click(screen.getByRole('button', { name: /Discard/ }));
    expect(leavingAsks()).toBe(false);
  });

  it('closed and opened again: the edits are back, and a line says so', async () => {
    openEditor();
    await until(() => screen.queryByTestId('formula-input') !== null);
    fireEvent.click(drawnCell(1, 1));
    fireEvent.change(screen.getByTestId('formula-input'), { target: { value: '4242' } });
    fireEvent.keyDown(screen.getByTestId('formula-input'), { key: 'Enter' });
    cleanup();
    closeTab();
    keepFor(PRIYA.id);
    openEditor();
    await until(() => screen.queryByTestId('edits-restored') !== null);
    expect(screen.getByTestId('edits-restored').textContent).toContain('1 change');
    expect(screen.getByTestId('save-edits').textContent).toContain('1 change');
  });

  it('the same draft edited in another tab: this tab says so, rather than one tab’s edits being lost', async () => {
    openEditor();
    await until(() => screen.queryByTestId('formula-input') !== null);
    fireEvent.click(drawnCell(1, 1));
    fireEvent.change(screen.getByTestId('formula-input'), { target: { value: '4242' } });
    fireEvent.keyDown(screen.getByTestId('formula-input'), { key: 'Enter' });
    expect(screen.queryByTestId('edited-elsewhere')).toBeNull();
    // the other tab writes its own edits for this draft, as the browser tells this tab
    act(() => {
      window.dispatchEvent(
        new StorageEvent('storage', {
          key: `kept:${PRIYA.id}:${KEPT.editor(DRAFT_ID)}`,
          newValue: '{"other":"tab"}',
        }),
      );
    });
    expect(screen.getByTestId('edited-elsewhere').textContent).toContain('another tab');
  });
});

describe('the merge page, with decisions not yet merged', () => {
  it('asks before the page is left, and keeps the decisions past the tab, said when back', async () => {
    openMerge();
    const card = await screen.findByTestId('conflict');
    expect(leavingAsks()).toBe(false);
    fireEvent.click(within(card).getByTestId('choose-branch'));
    expect(leavingAsks()).toBe(true);
    cleanup();
    closeTab();
    keepFor(PRIYA.id);
    openMerge();
    const restored = await screen.findByTestId('decisions-restored');
    expect(restored.textContent).toContain('1 decision');
    await waitFor(() =>
      expect(screen.getByTestId('decided-count').textContent).toBe('1 of 1 decided'),
    );
  });

  it('merged: the decisions are let go, and leaving asks nothing', async () => {
    openMerge();
    fireEvent.click(within(await screen.findByTestId('conflict')).getByTestId('choose-branch'));
    await waitFor(() =>
      expect(screen.getByTestId('complete-merge').getAttribute('aria-disabled')).not.toBe('true'),
    );
    fireEvent.click(screen.getByTestId('complete-merge'));
    await waitFor(() => expect(readKept(KEPT.decisions(5))).toBe(''));
    expect(leavingAsks()).toBe(false);
  });
});
