// @vitest-environment jsdom
/**
 * Someone else saved a newer version while the person was editing, and changed a place the person
 * edited too. "Put my edits on version N" never writes over their change quietly: each place both
 * changed is shown with both values, and the person keeps theirs or takes the newer version's
 * before anything is put on it. Places only the person changed go on as before.
 */
import { act, fireEvent, render, screen, within } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { beforeEach, describe, expect, it } from 'vitest';
import type { WorkbookModel } from '../../src/engine/browser';
import { App } from '../../src/web/App';
import { keepFor } from '../../src/web/kept';
import { ToastProvider } from '../../src/web/toast';
import { failing, fakeApi, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import draft from './fixtures/drafts-5.json';
import { drawnCell, layOutGrids } from './grid-layout';
import { INSTANCE, PRIYA } from './instances';
import { freshTab } from './storage-modes';
import { unavailable } from './unavailable';

const MAY_EDIT = {
  role: 'owner',
  actions: ['read', 'comment', 'review', 'contribute', 'merge', 'manage', 'administer'],
  refusals: {},
};
const DRAFT_ID = draft.draft.id;
const OLD = draft.head;
const NEWER = {
  ...draft.head,
  id: draft.head.id + 1,
  number: draft.head.number + 1,
  authorId: 'elena',
};
const MOVED = 'Another version was added to this draft since you started.';

function book(a1: number): WorkbookModel {
  return {
    sheets: [
      {
        name: 'Inputs',
        rowCount: 10,
        colCount: 4,
        cells: {
          '1:1': { r: 1, c: 1, value: a1, text: String(a1) },
          '2:1': { r: 2, c: 1, value: 5, text: '5' },
        },
      },
    ],
  };
}
const docOf = (first: string): { blocks: { index: number; kind: 'p'; text: string }[] } => ({
  blocks: [
    { index: 0, kind: 'p', text: first },
    { index: 1, kind: 'p', text: 'Second.' },
  ],
});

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

/** The editor on the old version; Elena's newer version arrives with the first save. */
function openEditor(kind: 'docx' | 'xlsx'): FakeCall[] {
  let moved = false;
  const views =
    kind === 'xlsx'
      ? {
          old: { kind, version: OLD, model: book(1100) },
          newer: { kind, version: NEWER, model: book(2000) },
        }
      : {
          old: { kind, version: OLD, model: docOf('The rent is 100.') },
          newer: { kind, version: NEWER, model: docOf('The rent is 110.') },
        };
  const api = fakeApi({
    '/instance': INSTANCE,
    '/me': PRIYA,
    '/bootstrap': bootstrap,
    [`/drafts/${DRAFT_ID}`]: () => ({
      ...draft,
      file: { ...draft.file, kind },
      access: MAY_EDIT,
      head: moved ? NEWER : OLD,
    }),
    [`/versions/${OLD.id}/view`]: views.old,
    [`/versions/${NEWER.id}/view`]: views.newer,
    [`/drafts/${DRAFT_ID}/${kind === 'docx' ? 'doc-edits' : 'edits'}`]: (call: FakeCall) => {
      if ((call.body as { headVersionId: number }).headVersionId === NEWER.id) return NEWER;
      moved = true;
      return failing(409, MOVED, { code: 'conflict', reason: 'head_moved' })();
    },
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

const saves = (calls: FakeCall[]): FakeCall[] =>
  calls.filter((c) => c.method === 'POST' && /\/(doc-)?edits$/.test(c.path));

/** Types into A1 (which Elena changed) and A2 (which she did not), then saves: refused. */
async function editCellsAndSave(): Promise<void> {
  await until(() => screen.queryByTestId('formula-input') !== null);
  for (const [r, value] of [
    [1, '4242'],
    [2, '6'],
  ] as const) {
    fireEvent.click(drawnCell(r, 1));
    fireEvent.change(screen.getByTestId('formula-input'), { target: { value } });
    fireEvent.keyDown(screen.getByTestId('formula-input'), { key: 'Enter' });
  }
  fireEvent.click(screen.getByTestId('save-edits'));
  await until(() => screen.queryByTestId('put-on-newer') !== null);
}

async function askToPutOn(): Promise<HTMLElement> {
  fireEvent.click(screen.getByTestId('put-on-newer'));
  await until(() => screen.queryByTestId('both-changed') !== null);
  return screen.getByTestId('both-changed');
}

describe('putting edits on a newer version that changed the same place', () => {
  it('in a workbook: the cell both changed is shown with both values, and nothing is put on it yet', async () => {
    await openEditor('xlsx');
    await editCellsAndSave();
    const both = await askToPutOn();
    expect(both.textContent).toContain('Inputs!A1');
    expect(both.textContent).toContain('2000');
    expect(both.textContent).toContain('4242');
    // A2 changed only here: not asked about
    expect(both.textContent).not.toContain('Inputs!A2');
    expect(unavailable(screen.getByTestId('save-edits'))).toBe(true);
    expect(unavailable(screen.getByTestId('both-changed-put'))).toBe(true);
  });

  it('keeping yours: your value is saved on the newer version, with your other edits', async () => {
    const calls = await openEditor('xlsx');
    await editCellsAndSave();
    const both = await askToPutOn();
    fireEvent.click(within(both).getByLabelText(/Keep yours/));
    fireEvent.click(screen.getByTestId('both-changed-put'));
    await until(() => !unavailable(screen.getByTestId('save-edits')));
    fireEvent.click(screen.getByTestId('save-edits'));
    await until(() => saves(calls).length === 2);
    const sent = saves(calls)[1].body as { headVersionId: number; edits: unknown };
    expect(sent.headVersionId).toBe(NEWER.id);
    expect(JSON.stringify(sent.edits)).toContain('4242');
    expect(JSON.stringify(sent.edits)).toContain('"6"');
  });

  it('taking theirs: their value stays, and only your other edits are saved', async () => {
    const calls = await openEditor('xlsx');
    await editCellsAndSave();
    const both = await askToPutOn();
    fireEvent.click(within(both).getByLabelText(/Use version/));
    fireEvent.click(screen.getByTestId('both-changed-put'));
    await until(() => !unavailable(screen.getByTestId('save-edits')));
    expect(screen.getByTestId('save-edits').textContent).toContain('1 change');
    fireEvent.click(screen.getByTestId('save-edits'));
    await until(() => saves(calls).length === 2);
    const sent = saves(calls)[1].body as { edits: unknown };
    expect(JSON.stringify(sent.edits)).not.toContain('4242');
    expect(JSON.stringify(sent.edits)).toContain('"6"');
  });

  it('in a document: the paragraph both changed is asked about the same way', async () => {
    const calls = await openEditor('docx');
    await until(() => screen.queryByText('The rent is 100.') !== null);
    fireEvent.click(screen.getByText('The rent is 100.'));
    fireEvent.change(screen.getByTestId('para-editor'), { target: { value: 'The rent is 120.' } });
    fireEvent.click(screen.getByTestId('save-doc-edits'));
    await until(() => screen.queryByTestId('put-on-newer') !== null);
    const both = await askToPutOn();
    expect(both.textContent).toContain('Paragraph 1');
    expect(both.textContent).toContain('The rent is 110.');
    fireEvent.click(within(both).getByLabelText(/Keep yours/));
    fireEvent.click(screen.getByTestId('both-changed-put'));
    await until(() => !unavailable(screen.getByTestId('save-doc-edits')));
    fireEvent.click(screen.getByTestId('save-doc-edits'));
    await until(() => saves(calls).length === 2);
    expect(saves(calls)[1].body).toMatchObject({
      headVersionId: NEWER.id,
      blocks: [{ index: 0, text: 'The rent is 120.' }],
    });
  });
});
