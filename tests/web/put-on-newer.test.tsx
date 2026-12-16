// @vitest-environment jsdom
/**
 * Someone else saved a newer version ("version N") while the person was editing. "Put my edits on
 * version N" is a three-way merge, the server's: the version the edits were made on is the base,
 * version N one side and the edits the other, so rows and paragraphs pair as a change request's
 * merge pairs them. (Matched by address in the browser, an edit landed on the wrong row once
 * version N inserted one above.) Each clash is shown with the merge's own card, with the real
 * values of both sides, and decided before anything is saved; then the edits are put on version N
 * and saved together, and the editor shows the merged version, never the old one.
 */
import { act, fireEvent, render, screen, within } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { beforeEach, describe, expect, it } from 'vitest';
import type { WorkbookModel } from '../../src/engine/browser';
import { decisionsToken } from '../../src/shared/api/change-requests';
import type { MergeConflict } from '../../src/shared/api/engine';
import { App } from '../../src/web/App';
import { asRebaseShown, rebaseWords } from '../../src/web/pages/editor/rebase-words';
import { keepFor, KEPT, readKept } from '../../src/web/kept';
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
/** what saving the edits on version N makes: the merged file, as the draft's next version */
const MERGED = { ...NEWER, id: NEWER.id + 1, number: NEWER.number + 1, authorId: PRIYA.id };
const MOVED = 'Another version was added to this draft since you started.';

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
const DOC = {
  blocks: [
    { index: 0, kind: 'p', text: 'The rent is 100.' },
    { index: 1, kind: 'p', text: 'Second.' },
  ],
};

/** A1, which Elena changed in version N and Priya edited: the merge's conflict, as it shows it. */
const CELL_CLASH: MergeConflict = {
  id: 'cell|Inputs|A2',
  kind: 'cell',
  sheet: 'Inputs',
  // version N inserted a row above: the cell Priya typed in A1 is A2 there
  location: 'A2',
  description: 'Both changed this cell.',
  base: { exists: true, text: '1100' },
  main: { exists: true, text: '2000' },
  branch: { exists: true, text: '4242' },
  options: [],
  allowCustom: true,
};
const PARA_CLASH: MergeConflict = {
  id: 'para|0',
  kind: 'paragraph',
  // as the engine names a document's place
  sheet: 'Document',
  location: 'Paragraph 1',
  description: 'Both changed this paragraph.',
  base: { exists: true, text: 'The rent is 100.' },
  main: { exists: true, text: 'The rent is 110.' },
  branch: { exists: true, text: 'The rent is 120.' },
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

interface Body {
  editedOn: number;
  onto: number;
  edits: { kind: string; addr?: string; input?: string }[];
  blocks: { index: number; text: string }[];
  resolutions: Record<string, string>;
  message?: string;
}

/** The merge's preview for these decisions: the clash, decided or not. */
function previewFor(clash: MergeConflict, body: Body): object {
  const decided = clash.id in body.resolutions ? 1 : 0;
  return {
    editedOn: body.editedOn,
    onto: body.onto,
    decisions: decisionsToken(body.resolutions),
    clean: decided === 1,
    conflicts: [clash],
    conflictsFrom: 0,
    conflictCount: 1,
    decided,
    unresolved: 1 - decided,
    gone: [],
    goneCount: 0,
    notices: [],
  };
}

/** A save's answer that waits until the test gives it. */
function heldAnswer(): { held: Promise<unknown>; answer: (made: unknown) => void } {
  let release: ((made: unknown) => void) | null = null;
  const held = new Promise((resolve) => {
    release = resolve;
  });
  return { held, answer: (made) => release?.(made) };
}

interface Opened {
  calls: FakeCall[];
}

/** The editor on the old version; Elena's version N arrives with the first save. */
function openEditor(
  kind: 'docx' | 'xlsx',
  rebase: (call: FakeCall) => unknown = () => MERGED,
  more: Record<string, unknown> = {},
): Opened {
  let moved = false;
  const clash = kind === 'xlsx' ? CELL_CLASH : PARA_CLASH;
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
    [`/versions/${OLD.id}/view`]: { kind, version: OLD, model: kind === 'xlsx' ? BOOK : DOC },
    [`/drafts/${DRAFT_ID}/${kind === 'docx' ? 'doc-edits' : 'edits'}`]: () => {
      moved = true;
      return failing(409, MOVED, { code: 'conflict', reason: 'head_moved' })();
    },
    [`/drafts/${DRAFT_ID}/rebase-preview`]: (call: FakeCall) =>
      previewFor(clash, call.body as Body),
    [`/drafts/${DRAFT_ID}/rebase`]: rebase,
    ...more,
  });
  render(
    <MemoryRouter initialEntries={[`/d/${DRAFT_ID}/edit`]}>
      <ToastProvider>
        <App />
      </ToastProvider>
    </MemoryRouter>,
  );
  return { calls: api.calls };
}

const sent = (calls: FakeCall[], path: string): Body[] =>
  calls.filter((c) => c.method === 'POST' && c.path.endsWith(path)).map((c) => c.body as Body);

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

async function editParagraphAndSave(): Promise<void> {
  await until(() => screen.queryByText('The rent is 100.') !== null);
  fireEvent.click(screen.getByText('The rent is 100.'));
  fireEvent.change(screen.getByTestId('para-editor'), { target: { value: 'The rent is 120.' } });
  fireEvent.click(screen.getByTestId('save-doc-edits'));
  await until(() => screen.queryByTestId('put-on-newer') !== null);
}

async function askToPutOn(): Promise<HTMLElement> {
  fireEvent.click(screen.getByTestId('put-on-newer'));
  await until(() => screen.queryByTestId('conflict') !== null);
  return screen.getByTestId('put-on-newer-choice');
}

describe('putting edits on a newer version: a merge, the server’s', () => {
  it('is asked of the server with the edits as made, on the version they were made on', async () => {
    const { calls } = openEditor('xlsx');
    await editCellsAndSave();
    await askToPutOn();
    const [asked] = sent(calls, '/rebase-preview');
    expect([asked.editedOn, asked.onto]).toEqual([OLD.id, NEWER.id]);
    // addresses as typed on the version they were made on: the merge pairs the rows, not the page
    expect(asked.edits.map((e) => [e.addr, e.input])).toEqual([
      ['A1', '4242'],
      ['A2', '6'],
    ]);
    expect(asked.resolutions).toEqual({});
  });

  it('shows each clash with its real values from both sides, named for what they are', async () => {
    openEditor('xlsx');
    await editCellsAndSave();
    const choice = await askToPutOn();
    const card = within(choice).getByTestId('conflict');
    expect(card.textContent).toContain('A2');
    expect(within(card).getByTestId('choose-base').textContent).toContain(
      `Version ${OLD.number} (you started from)`,
    );
    expect(within(card).getByTestId('choose-base').textContent).toContain('1100');
    expect(within(card).getByTestId('choose-main').textContent).toContain(
      `Version ${NEWER.number} (now)`,
    );
    expect(within(card).getByTestId('choose-main').textContent).toContain('2000');
    expect(within(card).getByTestId('choose-branch').textContent).toContain('Your edits');
    expect(within(card).getByTestId('choose-branch').textContent).toContain('4242');
    expect(card.textContent).not.toMatch(/Main \(now\)|This draft/);
  });

  it('saves nothing until every clash is decided; the plain Save stays held', async () => {
    const { calls } = openEditor('xlsx');
    await editCellsAndSave();
    await askToPutOn();
    expect(unavailable(screen.getByTestId('put-on-newer-save'))).toBe(true);
    expect(unavailable(screen.getByTestId('save-edits'))).toBe(true);
    fireEvent.click(screen.getByTestId('put-on-newer-save'));
    expect(sent(calls, '/rebase')).toEqual([]);
    expect(screen.getByTestId('put-on-newer-choice').textContent).toContain('1 place left');
  });

  it('decided, the edits are put on version N and saved together, with the decisions', async () => {
    const { calls } = openEditor('xlsx');
    await editCellsAndSave();
    await askToPutOn();
    fireEvent.click(screen.getByTestId('choose-branch'));
    await until(() => !unavailable(screen.getByTestId('put-on-newer-save')));
    fireEvent.click(screen.getByTestId('put-on-newer-save'));
    await until(() => sent(calls, '/rebase').length === 1);
    const [saved] = sent(calls, '/rebase');
    expect([saved.editedOn, saved.onto]).toEqual([OLD.id, NEWER.id]);
    expect(saved.resolutions).toEqual({ [CELL_CLASH.id]: 'branch' });
    expect(saved.edits.map((e) => e.addr)).toEqual(['A1', 'A2']);
    const keyed = calls.find((c) => c.path.endsWith('/rebase'));
    expect(keyed?.headers?.['idempotency-key']).toBeTruthy();
  });

  it('saved: the editor leaves the old version for the draft, whose newest is the merged one', async () => {
    const { calls } = openEditor('xlsx');
    await editCellsAndSave();
    await askToPutOn();
    fireEvent.click(screen.getByTestId('choose-main'));
    await until(() => !unavailable(screen.getByTestId('put-on-newer-save')));
    fireEvent.click(screen.getByTestId('put-on-newer-save'));
    await until(() => screen.queryByText('Saved as a new draft version') !== null);
    // the draft page, as after any save: it lists the merged version as the newest
    await until(() => screen.queryByTestId('formula-input') === null);
    expect(screen.queryByTestId('formula-input')).toBeNull();
    expect(readKept(KEPT.editor(DRAFT_ID))).toBe('');
    expect(sent(calls, '/edits')).toHaveLength(1);
  });

  it('typed more while it saved: the editor opens on the merged version, with what was typed since', async () => {
    const { held, answer } = heldAnswer();
    // the merged file: version N's inserted row above, Priya's 4242 on the row it belongs to
    const mergedBook: WorkbookModel = {
      sheets: [
        {
          name: 'Inputs',
          rowCount: 11,
          colCount: 4,
          cells: {
            '1:1': { r: 1, c: 1, value: 'Inserted by Elena', text: 'Inserted by Elena' },
            '2:1': { r: 2, c: 1, value: 4242, text: '4242' },
          },
        },
      ],
    };
    const { calls } = openEditor('xlsx', () => held, {
      [`/versions/${MERGED.id}/view`]: { kind: 'xlsx', version: MERGED, model: mergedBook },
    });
    await editCellsAndSave();
    await askToPutOn();
    fireEvent.click(screen.getByTestId('choose-branch'));
    await until(() => !unavailable(screen.getByTestId('put-on-newer-save')));
    fireEvent.click(screen.getByTestId('put-on-newer-save'));
    await until(() => sent(calls, '/rebase').length === 1);
    fireEvent.click(drawnCell(3, 1));
    fireEvent.change(screen.getByTestId('formula-input'), { target: { value: '7' } });
    fireEvent.keyDown(screen.getByTestId('formula-input'), { key: 'Enter' });
    answer(MERGED);
    await until(() => screen.queryByTestId('save-done-since') !== null);
    // the merged version's own values, never the old version's model with the edits laid on it
    expect(drawnCell(1, 1).textContent).toContain('Inserted by Elena');
    expect(drawnCell(2, 1).textContent).toContain('4242');
    expect(screen.getByTestId('save-edits').textContent).toContain('1 change');
  });

  it('refused as not every clash decided: the server’s words, and its clashes asked again', async () => {
    const { calls } = openEditor('xlsx', () =>
      failing(409, 'A conflict is not decided yet.', {
        code: 'conflict',
        reason: 'unresolved_conflicts',
      })(),
    );
    await editCellsAndSave();
    await askToPutOn();
    fireEvent.click(screen.getByTestId('choose-branch'));
    await until(() => !unavailable(screen.getByTestId('put-on-newer-save')));
    const asks = sent(calls, '/rebase-preview').length;
    fireEvent.click(screen.getByTestId('put-on-newer-save'));
    await until(() => screen.queryByTestId('put-on-newer-refused') !== null);
    expect(screen.getByTestId('put-on-newer-refused').textContent).toContain(
      'A conflict is not decided yet.',
    );
    await until(() => sent(calls, '/rebase-preview').length > asks);
    expect(screen.getByTestId('formula-input')).toBeTruthy();
  });

  it('in a document: the paragraph both changed is decided the same way, and saved as paragraphs', async () => {
    const { calls } = openEditor('docx');
    await editParagraphAndSave();
    const choice = await askToPutOn();
    expect(within(choice).getByTestId('choose-main').textContent).toContain('The rent is 110.');
    fireEvent.click(screen.getByTestId('choose-branch'));
    await until(() => !unavailable(screen.getByTestId('put-on-newer-save')));
    fireEvent.click(screen.getByTestId('put-on-newer-save'));
    await until(() => sent(calls, '/rebase').length === 1);
    expect(sent(calls, '/rebase')[0]).toMatchObject({
      editedOn: OLD.id,
      onto: NEWER.id,
      blocks: [{ index: 0, text: 'The rent is 120.' }],
      resolutions: { [PARA_CLASH.id]: 'branch' },
    });
  });
});

describe('the engine’s words, said for a rebase', () => {
  it('"Main" is version N and "the draft" is your edits, in descriptions and the other options', () => {
    expect(rebaseWords('Main deleted row 2; this draft edited it.', 7)).toBe(
      'Version 7 deleted row 2; your edits edited it.',
    );
    expect(rebaseWords('Keep both rows: Main’s, then the draft’s', 7)).toBe(
      'Keep both rows: version 7’s, then yours',
    );
    expect(rebaseWords('Use the draft’s row', 7)).toBe('Use your row');
  });

  it('a conflict shown: its description and its other options reworded; the server’s two labels kept', () => {
    const shown = asRebaseShown(
      {
        ...CELL_CLASH,
        description: 'Main and the draft both changed this cell.',
        options: [
          { key: 'main', label: 'Use version 7’s' },
          { key: 'both', label: 'Keep both: Main’s row, then the draft’s' },
        ],
      },
      7,
    );
    expect(shown.description).toBe('Version 7 and your edits both changed this cell.');
    expect(shown.options.map((o) => o.label)).toEqual([
      'Use version 7’s',
      'Keep both: version 7’s row, then yours',
    ]);
  });
});
