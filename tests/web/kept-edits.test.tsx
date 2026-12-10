// @vitest-environment jsdom
/**
 * Edits in the editor are thrown away only by the person. A save that runs out of time makes every
 * page load again, and someone else may have saved a version meanwhile: the editor stays on the
 * version the edits were made on, with the edits, and offers to put them on the newer one. Leaving
 * the editor and coming back finds them too, with the version they were made on.
 */
import { act, fireEvent, render, screen } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { WorkbookModel } from '../../src/engine/browser';
import { App } from '../../src/web/App';
import { WRITE_TIME_LIMIT_MS } from '../../src/web/api/client';
import { ASK_AGAIN_MOST_MS } from '../../src/web/api/useAskAgain';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi, notYet, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import draft from './fixtures/drafts-5.json';
import { drawnCell, layOutGrids } from './grid-layout';
import { INSTANCE, PRIYA } from './instances';

const MAY_EDIT = {
  role: 'owner',
  actions: ['read', 'comment', 'review', 'contribute', 'merge', 'manage', 'administer'],
  refusals: {},
};
const DRAFT_ID = draft.draft.id;
const OLD = draft.head;
const NEWER = { ...draft.head, id: draft.head.id + 1, number: draft.head.number + 1 };
const DOC_VIEW = {
  kind: 'docx',
  version: OLD,
  model: { blocks: [{ index: 0, kind: 'p', text: 'The rent is 100.' }] },
};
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
const SHEET_VIEW = { kind: 'xlsx', version: OLD, model: BOOK };

layOutGrids({ viewPx: 400, rows: 15 });
beforeEach(() => sessionStorage.clear());
afterEach(() => vi.useRealTimers());

const realSetTimeout = globalThis.setTimeout;
const realWait = (ms: number): Promise<void> =>
  new Promise((resolve) => {
    realSetTimeout(resolve, ms);
  });

async function until(seen: () => boolean): Promise<void> {
  for (let step = 0; step < 300 && !seen(); step += 1) {
    await act(async () => {
      await realWait(10);
    });
  }
}

interface Opened {
  calls: FakeCall[];
  unmount: () => void;
}

/**
 * The editor on `kind`'s draft. `saveHeld`: the save never answers, and someone else's version is
 * the draft's newest from the moment it was sent.
 */
function openEditor(kind: 'docx' | 'xlsx', saveHeld: boolean): Opened {
  let someoneSaved = false;
  const file = { ...draft.file, kind };
  const save = `/drafts/${DRAFT_ID}/${kind === 'docx' ? 'doc-edits' : 'edits'}`;
  const api = fakeApi({
    '/instance': INSTANCE,
    '/me': PRIYA,
    '/bootstrap': bootstrap,
    [`/drafts/${DRAFT_ID}`]: () => ({
      ...draft,
      file,
      access: MAY_EDIT,
      head: someoneSaved ? NEWER : OLD,
    }),
    [`/versions/${OLD.id}/view`]: kind === 'docx' ? DOC_VIEW : SHEET_VIEW,
    [`/versions/${NEWER.id}/view`]: kind === 'docx' ? { ...DOC_VIEW, version: NEWER } : SHEET_VIEW,
    [save]: () => {
      if (!saveHeld) return OLD;
      someoneSaved = true;
      return new Promise(() => notYet);
    },
  });
  const { unmount } = render(
    <MemoryRouter initialEntries={[`/d/${DRAFT_ID}/edit`]}>
      <ToastProvider>
        <App />
      </ToastProvider>
    </MemoryRouter>,
  );
  return { calls: api.calls, unmount };
}

async function editParagraph(): Promise<void> {
  await until(() => screen.queryByText('The rent is 100.') !== null);
  fireEvent.click(screen.getByText('The rent is 100.'));
  fireEvent.change(screen.getByTestId('para-editor'), { target: { value: 'The rent is 120.' } });
}

async function editCell(): Promise<void> {
  await until(() => screen.queryByTestId('formula-input') !== null);
  fireEvent.click(drawnCell(1, 1));
  const bar = screen.getByTestId('formula-input');
  fireEvent.change(bar, { target: { value: '4242' } });
  fireEvent.keyDown(bar, { key: 'Enter' });
}

/** The save is sent, and runs out of time while someone else saves a version. */
async function saveRunsOutOfTime(testId: string): Promise<void> {
  vi.useFakeTimers({ shouldAdvanceTime: true });
  fireEvent.click(screen.getByTestId(testId));
  await act(async () => {
    // asked again with the same key for twice the time limit, then given up on
    await vi.advanceTimersByTimeAsync(2 * WRITE_TIME_LIMIT_MS + ASK_AGAIN_MOST_MS);
  });
  await until(() => screen.queryByTestId('draft-moved') !== null);
}

const viewedNewer = (calls: FakeCall[]): boolean =>
  calls.some((c) => c.path === `/versions/${NEWER.id}/view`);

describe('edits in the editor', () => {
  it('in a document stay through a save that runs out of time, with the newer version offered', async () => {
    const { calls } = openEditor('docx', true);
    await editParagraph();
    await saveRunsOutOfTime('save-doc-edits');
    expect((screen.getByTestId('para-editor') as HTMLTextAreaElement).value).toBe(
      'The rent is 120.',
    );
    expect(screen.getByTestId('draft-moved').textContent).toContain(
      `Put my edits on version ${NEWER.number}`,
    );
    expect(viewedNewer(calls)).toBe(false);
  });

  it('in a workbook stay through a save that runs out of time, with the newer version offered', async () => {
    const { calls } = openEditor('xlsx', true);
    await editCell();
    await saveRunsOutOfTime('save-edits');
    expect(drawnCell(1, 1).textContent).toContain('4242');
    expect(screen.getByTestId('draft-moved').textContent).toContain(
      `Put my edits on version ${NEWER.number}`,
    );
    expect(viewedNewer(calls)).toBe(false);
  });

  it('are there on coming back to the editor, and are saved on the version they were made on', async () => {
    const first = openEditor('docx', false);
    await editParagraph();
    first.unmount();
    const { calls } = openEditor('docx', false);
    await until(() => screen.queryByText('The rent is 120.', { exact: false }) !== null);
    fireEvent.click(screen.getByTestId('save-doc-edits'));
    await until(() => calls.some((c) => c.path.endsWith('/doc-edits')));
    const sent = calls.find((c) => c.path.endsWith('/doc-edits'))?.body as {
      blocks: unknown;
      headVersionId: number;
    };
    expect(sent.blocks).toEqual([{ index: 0, text: 'The rent is 120.' }]);
    expect(sent.headVersionId).toBe(OLD.id);
  });

  it('are gone once saved', async () => {
    const first = openEditor('docx', false);
    await editParagraph();
    fireEvent.click(screen.getByTestId('save-doc-edits'));
    await until(() => first.calls.some((c) => c.path.endsWith('/doc-edits')));
    await act(async () => {
      await realWait(20);
    });
    first.unmount();
    openEditor('docx', false);
    await until(() => screen.queryByText('The rent is 100.') !== null);
    expect(screen.queryByText('The rent is 120.', { exact: false })).toBeNull();
  });
});
