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
import { fireEvent, render, screen, within } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { beforeEach, describe, expect, it } from 'vitest';
import type { WorkbookModel } from '../../src/engine/browser';
import { decisionsToken } from '../../src/shared/api/change-requests';
import type { MergeConflict } from '../../src/shared/api/engine';
import { App } from '../../src/web/App';
import { VersionView } from '../../src/shared/api/records';
import { rebaseSides } from '../../src/web/pages/editor/PutOnNewerChoice';
import { asRebaseShown, rebaseWords } from '../../src/web/pages/editor/rebase-words';
import { keepFor, KEPT, readKept } from '../../src/web/kept';
import { ToastProvider } from '../../src/web/toast';
import { failing, fakeApi, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import draft from './fixtures/drafts-5.json';
import { drawnCell, layOutGrids } from './grid-layout';
import { INSTANCE, PRIYA } from './instances';
import { freshTab } from './storage-modes';
import { until, settle } from './page-clock';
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
      `Draft version ${OLD.number} (you started from)`,
    );
    expect(within(card).getByTestId('choose-base').textContent).toContain('1100');
    expect(within(card).getByTestId('choose-main').textContent).toContain(
      `Draft version ${NEWER.number} (now)`,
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

  it('while it saves, typing is held: nothing typed then could land on the wrong row', async () => {
    const { held, answer } = heldAnswer();
    const { calls } = openEditor('xlsx', () => held);
    await editCellsAndSave();
    await askToPutOn();
    fireEvent.click(screen.getByTestId('choose-branch'));
    await until(() => !unavailable(screen.getByTestId('put-on-newer-save')));
    fireEvent.click(screen.getByTestId('put-on-newer-save'));
    await until(() => sent(calls, '/rebase').length === 1);
    // version N's rows are not the ones on screen: a cell typed now has no address to carry it to
    fireEvent.click(drawnCell(3, 1));
    const input = screen.getByTestId('formula-input');
    expect(input.hasAttribute('readonly')).toBe(true);
    expect((screen.getByTestId('insert-row') as HTMLButtonElement).disabled).toBe(true);
    expect(screen.getByTestId('typing-held').textContent).toContain(
      `Typing is paused while your edits are put on draft version ${NEWER.number}`,
    );
    answer(MERGED);
    await until(() => screen.queryByText('Saved as a new draft version') !== null);
    expect(readKept(KEPT.editor(DRAFT_ID))).toBe('');
  });

  it('a save put on version N that is refused: typing opens again', async () => {
    openEditor('xlsx', () =>
      failing(409, 'A conflict is not decided yet.', {
        code: 'conflict',
        reason: 'unresolved_conflicts',
      })(),
    );
    await editCellsAndSave();
    await askToPutOn();
    fireEvent.click(screen.getByTestId('choose-branch'));
    await until(() => !unavailable(screen.getByTestId('put-on-newer-save')));
    fireEvent.click(screen.getByTestId('put-on-newer-save'));
    await until(() => screen.queryByTestId('put-on-newer-refused') !== null);
    expect(screen.queryByTestId('typing-held')).toBeNull();
    fireEvent.click(drawnCell(3, 1));
    expect(screen.getByTestId('formula-input').hasAttribute('readonly')).toBe(false);
  });

  it('in a document, the paragraph being edited is held the same way while it saves', async () => {
    const { held } = heldAnswer();
    const { calls } = openEditor('docx', () => held);
    await editParagraphAndSave();
    await askToPutOn();
    fireEvent.click(screen.getByTestId('choose-branch'));
    await until(() => !unavailable(screen.getByTestId('put-on-newer-save')));
    fireEvent.click(screen.getByTestId('put-on-newer-save'));
    await until(() => sent(calls, '/rebase').length === 1);
    expect(screen.getByTestId('para-editor').hasAttribute('readonly')).toBe(true);
    expect(screen.getByTestId('typing-held')).toBeTruthy();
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

/** what the whole clashes were asked for with */
const wholeAsks = (calls: FakeCall[]): { conflictId: string; editedOn: number; onto: number }[] =>
  calls
    .filter((c) => c.path.endsWith('/rebase-conflict'))
    .map((c) => c.body as { conflictId: string; editedOn: number; onto: number });

/** Types a final value into the clash's own box, one key at a time, as a person does. */
function typeSlowly(text: string): void {
  for (let n = 1; n <= text.length; n += 1) {
    fireEvent.change(screen.getByTestId('custom-input'), { target: { value: text.slice(0, n) } });
  }
}

const box = (): HTMLInputElement => screen.getByTestId('custom-input') as HTMLInputElement;

describe('a final value typed in a clash (fourteenth web look, must 1)', () => {
  it('asks for one preview once the typing pauses, not one per key', async () => {
    const { calls } = openEditor('xlsx');
    await editCellsAndSave();
    await askToPutOn();
    const asks = sent(calls, '/rebase-preview').length;
    typeSlowly('typed final');
    // asked once the typing pauses, about all that was typed
    await until(() => sent(calls, '/rebase-preview').length > asks);
    await settle();
    const after = sent(calls, '/rebase-preview').slice(asks);
    expect(after).toHaveLength(1);
    expect(Object.values(after[0].resolutions)).toEqual(['custom:typed final']);
  });

  it('a preview refused keeps the box and what is typed in it, holds Save, and asks again', async () => {
    let refuse = false;
    const { calls } = openEditor('xlsx', undefined, {
      [`/drafts/${DRAFT_ID}/rebase-preview`]: (call: FakeCall) =>
        refuse
          ? failing(429, 'Too many previews: wait a moment.')()
          : previewFor(CELL_CLASH, call.body as Body),
    });
    await editCellsAndSave();
    await askToPutOn();
    refuse = true;
    typeSlowly('typed f');
    await until(() => screen.queryByTestId('put-on-newer-preview-failed') !== null);
    expect(screen.getByTestId('put-on-newer-preview-failed').textContent).toContain('Too many');
    // the box is still there, and the rest of the typing goes into it
    typeSlowly('typed final');
    expect((screen.getByTestId('custom-input') as HTMLInputElement).value).toBe('typed final');
    expect(unavailable(screen.getByTestId('put-on-newer-save'))).toBe(true);
    refuse = false;
    fireEvent.click(screen.getByRole('button', { name: /Try again/ }));
    await until(() => !unavailable(screen.getByTestId('put-on-newer-save')));
    expect(Object.values(sent(calls, '/rebase-preview').at(-1)?.resolutions ?? {})).toEqual([
      'custom:typed final',
    ]);
    fireEvent.click(screen.getByTestId('put-on-newer-save'));
    await until(() => sent(calls, '/rebase').length > 0);
    expect(Object.values(sent(calls, '/rebase')[0].resolutions)).toEqual(['custom:typed final']);
  });
});

describe('a clash cut short in the preview', () => {
  const LONG = `${'4242 '.repeat(4000)}end`;
  const CLIPPED = {
    ...CELL_CLASH,
    branch: { exists: true, text: '4242 4242 …' },
    clipped: true as const,
  };
  const clippedPreview = (call: FakeCall): object => ({
    ...previewFor(CELL_CLASH, call.body as Body),
    conflicts: [CLIPPED],
  });
  // as the server answers: the clash cut short, carrying the decision sent for it
  const decidedPreview = (call: FakeCall): object => {
    const chosen = (call.body as Body).resolutions[CELL_CLASH.id];
    return {
      ...previewFor(CELL_CLASH, call.body as Body),
      conflicts: [chosen === undefined ? CLIPPED : { ...CLIPPED, resolution: chosen }],
    };
  };
  it('cannot be decided as shown; fetched whole by the same rebase, then decided and saved', async () => {
    const { calls } = openEditor('xlsx', () => MERGED, {
      [`/drafts/${DRAFT_ID}/rebase-preview`]: clippedPreview,
      [`/drafts/${DRAFT_ID}/rebase-conflict`]: () => ({
        editedOn: OLD.id,
        onto: NEWER.id,
        conflict: {
          ...CELL_CLASH,
          branch: { exists: true, text: LONG },
          description: 'Main and the draft both changed this cell.',
        },
      }),
    });
    await editCellsAndSave();
    await askToPutOn();
    expect(screen.getByTestId('conflict-cut-short')).toBeTruthy();
    fireEvent.click(screen.getByTestId('choose-branch'));
    expect(sent(calls, '/rebase-preview').at(-1)?.resolutions).toEqual({});
    fireEvent.click(screen.getByTestId('show-whole'));
    await until(() => screen.queryByTestId('conflict-cut-short') === null);
    expect(wholeAsks(calls)).toEqual([
      expect.objectContaining({ conflictId: CELL_CLASH.id, editedOn: OLD.id, onto: NEWER.id }),
    ]);
    const card = screen.getByTestId('conflict');
    expect(card.textContent).toContain('end');
    // the engine's words said for a rebase, as in the preview
    expect(card.textContent).toContain(`Draft version ${NEWER.number} and your edits both changed`);
    fireEvent.click(screen.getByTestId('choose-branch'));
    await until(() => !unavailable(screen.getByTestId('put-on-newer-save')));
    fireEvent.click(screen.getByTestId('put-on-newer-save'));
    await until(() => sent(calls, '/rebase').length === 1);
    expect(sent(calls, '/rebase')[0].resolutions).toEqual({ [CELL_CLASH.id]: 'branch' });
  });

  it('stays whole while it is decided: typed, paused, typed on, saved as typed (fifteenth look, must 1)', async () => {
    const { calls } = openEditor('xlsx', () => MERGED, {
      [`/drafts/${DRAFT_ID}/rebase-preview`]: decidedPreview,
      [`/drafts/${DRAFT_ID}/rebase-conflict`]: () => ({
        editedOn: OLD.id,
        onto: NEWER.id,
        conflict: { ...CELL_CLASH, branch: { exists: true, text: LONG } },
      }),
    });
    await editCellsAndSave();
    await askToPutOn();
    fireEvent.click(screen.getByTestId('show-whole'));
    await until(() => screen.queryByTestId('conflict-cut-short') === null);
    const askedAbout = (text: string): boolean =>
      sent(calls, '/rebase-preview').some(
        (body) => body.resolutions[CELL_CLASH.id] === `custom:${text}`,
      );
    fireEvent.change(box(), { target: { value: 'ab' } });
    await until(() => askedAbout('ab'));
    await settle();
    expect(screen.queryByTestId('conflict-cut-short')).toBeNull();
    expect(box().readOnly).toBe(false);
    fireEvent.change(box(), { target: { value: 'abcd' } });
    await until(() => askedAbout('abcd'));
    await settle();
    expect(box().value).toBe('abcd');
    // a choice after it keeps the clash whole as well
    fireEvent.click(screen.getByTestId('choose-branch'));
    await until(
      () => sent(calls, '/rebase-preview').at(-1)?.resolutions[CELL_CLASH.id] === 'branch',
    );
    await settle();
    expect(screen.queryByTestId('conflict-cut-short')).toBeNull();
    expect(unavailable(screen.getByTestId('choose-main'))).toBe(false);
    expect(wholeAsks(calls)).toHaveLength(1);
  });

  it('a clash the server no longer has: said, and the clashes compared again', async () => {
    const { calls } = openEditor('xlsx', () => MERGED, {
      [`/drafts/${DRAFT_ID}/rebase-preview`]: clippedPreview,
      [`/drafts/${DRAFT_ID}/rebase-conflict`]: failing(404, 'Not found.', { code: 'not_found' }),
    });
    await editCellsAndSave();
    await askToPutOn();
    const asks = sent(calls, '/rebase-preview').length;
    fireEvent.click(screen.getByTestId('show-whole'));
    await until(() => sent(calls, '/rebase-preview').length > asks);
    await until(() => screen.queryByText(/This clash changed since it was shown/) !== null);
    expect(screen.getByTestId('conflict-cut-short')).toBeTruthy();
  });
});

describe('the versions on the card say whose they are', () => {
  it('edits made on Main’s version the draft started from, put on the draft’s first version', () => {
    // a draft's versions are numbered apart from Main's: "Version 4" beside "Version 1" misled
    const started = VersionView.parse({ ...OLD, draftId: null, number: 4 });
    const draftFirst = VersionView.parse({ ...NEWER, draftId: DRAFT_ID, number: 1 });
    expect(rebaseSides(started, draftFirst)).toMatchObject({
      base: 'Main version 4 (you started from)',
      main: 'Draft version 1 (now)',
    });
  });
});

describe('the engine’s words, said for a rebase', () => {
  it('"Main" is the version they go on, named whose it is, and "the draft" is your edits, in descriptions and the other options', () => {
    expect(rebaseWords('Main deleted row 2; this draft edited it.', 'draft version 7')).toBe(
      'Draft version 7 deleted row 2; your edits edited it.',
    );
    expect(rebaseWords('Keep both rows: Main’s, then the draft’s', 'draft version 7')).toBe(
      'Keep both rows: draft version 7’s, then yours',
    );
    expect(rebaseWords('Use the draft’s row', 'draft version 7')).toBe('Use your row');
  });

  it('a conflict shown: its description and its other options reworded; the server’s two labels kept', () => {
    const shown = asRebaseShown(
      {
        ...CELL_CLASH,
        description: 'Main and the draft both changed this cell.',
        options: [
          { key: 'main', label: 'Use draft version 7’s' },
          { key: 'both', label: 'Keep both: Main’s row, then the draft’s' },
        ],
      },
      'draft version 7',
    );
    expect(shown.description).toBe('Draft version 7 and your edits both changed this cell.');
    expect(shown.options.map((o) => o.label)).toEqual([
      'Use draft version 7’s',
      'Keep both: draft version 7’s row, then yours',
    ]);
  });
});
