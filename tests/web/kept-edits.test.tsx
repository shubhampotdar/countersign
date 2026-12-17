// @vitest-environment jsdom
/**
 * Edits in the editor are thrown away only by the person. A save whose answer is lost is not
 * guessed at: the server is asked what became of it (must 1 of the fourth look). Done, the editor
 * leaves as after its own answer; nothing written, the edits stay with "save again"; no word, the
 * editor says it cannot tell and offers to check again, never that nothing was saved or that
 * someone else saved. The attempt is kept with the edits, so a reload during "Still saving" asks
 * the same question. A newer version of the person's own is said to be theirs, and while the last
 * save's outcome is unknown, comparing it comes before putting the edits on it. Leaving the editor
 * and coming back finds the edits too, with the version they were made on.
 */
import { act, fireEvent, render, screen } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { decisionsToken } from '../../src/shared/api/change-requests';
import { keepFor } from '../../src/web/kept';
import type { WorkbookModel } from '../../src/engine/browser';
import { App } from '../../src/web/App';
import { WRITE_TIME_LIMIT_MS } from '../../src/web/api/client';
import { ASK_AGAIN_MOST_MS } from '../../src/web/api/useAskAgain';
import { ToastProvider } from '../../src/web/toast';
import { failing, fakeApi, type FakeAnswer, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import draft from './fixtures/drafts-5.json';
import { drawnCell, layOutGrids } from './grid-layout';
import { INSTANCE, PRIYA } from './instances';
import { unavailable } from './unavailable';
import { passUntil, until } from './page-clock';
import { freshTab, reloadTab, STORAGE_MODES, storedText } from './storage-modes';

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
/** the key of every attempt here, so the question about it has a known address */
const KEY = 'attempt-0001-of-the-test';
const OUTCOME = `/idempotency/${KEY}`;
beforeEach(() => {
  freshTab();
  keepFor(PRIYA.id);
  vi.spyOn(crypto, 'randomUUID').mockReturnValue(KEY);
});
afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

interface Opened {
  calls: FakeCall[];
  unmount: () => void;
}

/** How the server treats the save: answers it, or never gets an answer back to the browser. */
interface Server {
  saveAnswers: boolean;
  /** what the save is answered with instead, when given */
  save?: FakeAnswer;
  /** what GET /idempotency/:key says, asked each time; a throw is "cannot be reached" */
  outcome?: () => unknown;
  /** the draft's newest version as the page loads it */
  head?: () => typeof OLD;
}

function openEditor(kind: 'docx' | 'xlsx', server: Server): Opened {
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
      head: server.head?.() ?? OLD,
    }),
    [`/versions/${OLD.id}/view`]: kind === 'docx' ? DOC_VIEW : SHEET_VIEW,
    [`/versions/${NEWER.id}/view`]: kind === 'docx' ? { ...DOC_VIEW, version: NEWER } : SHEET_VIEW,
    [save]: server.save ?? (() => (server.saveAnswers ? OLD : dropped())),
    [OUTCOME]: () => (server.outcome ?? dropped)(),
    // the edits put on a newer version: the server's merge, with nothing clashing here
    [`/drafts/${DRAFT_ID}/rebase-preview`]: (call: FakeCall) => {
      const body = call.body as { editedOn: number; onto: number };
      return {
        editedOn: body.editedOn,
        onto: body.onto,
        decisions: decisionsToken({}),
        clean: true,
        conflicts: [],
        conflictsFrom: 0,
        conflictCount: 0,
        decided: 0,
        unresolved: 0,
        gone: [],
        goneCount: 0,
        notices: [],
      };
    },
    [`/drafts/${DRAFT_ID}/rebase`]: { ...NEWER, id: NEWER.id + 1, number: NEWER.number + 1 },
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

const dropped = (): never => {
  throw new TypeError('Failed to fetch');
};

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

/** The save is sent; its answer never arrives, and the app asks about it until it gives up. */
async function saveAnswerLost(testId: string): Promise<void> {
  vi.useFakeTimers();
  fireEvent.click(screen.getByTestId(testId));
  await act(async () => {
    await vi.advanceTimersByTimeAsync(2 * WRITE_TIME_LIMIT_MS + 8 * ASK_AGAIN_MOST_MS);
  });
}

const saves = (calls: FakeCall[]): FakeCall[] =>
  calls.filter((c) => c.method === 'POST' && /\/(doc-)?edits$/.test(c.path));
const said = (): string => document.body.textContent ?? '';
const DONE = { state: 'done', status: 201, body: NEWER_OWN(), canOpen: true };
function NEWER_OWN(): typeof OLD {
  return { ...NEWER, authorId: PRIYA.id };
}

/** every test here, with the browser's storage working, full, and throwing on any access */
describe.each(STORAGE_MODES)('with storage %s', (mode) => {
  beforeEach(() => freshTab(mode));

  describe('edits in the editor, when the answer to a save is lost', () => {
    it('in a document: the server cannot be asked either, so the editor says it cannot tell, keeps the edits, and never blames anyone', async () => {
      // the reviewer's probe: every answer to the save dropped, and the version made is Priya's own
      let made = false;
      const { calls } = openEditor('docx', {
        saveAnswers: false,
        head: () => (made ? NEWER_OWN() : OLD),
      });
      await editParagraph();
      made = true;
      await saveAnswerLost('save-doc-edits');
      await until(() => screen.queryByTestId('save-unknown') !== null);
      expect(screen.getByTestId('save-unknown').textContent).toMatch(/cannot tell/);
      expect(said()).not.toMatch(/Someone saved|nothing was saved|Nothing was saved/);
      expect((screen.getByTestId('para-editor') as HTMLTextAreaElement).value).toBe(
        'The rent is 120.',
      );
      // the save is sent once: asking about it is not sending it again
      expect(saves(calls)).toHaveLength(1);
      expect(unavailable(screen.getByTestId('save-doc-edits'))).toBe(true);
    });

    it('in a workbook: the server says it was done, so the editor leaves as after its own answer', async () => {
      const { calls } = openEditor('xlsx', { saveAnswers: false, outcome: () => DONE });
      await editCell();
      await saveAnswerLost('save-edits');
      await until(() => screen.queryByTestId('save-edits') === null);
      expect(screen.queryByTestId('save-edits')).toBeNull();
      expect(saves(calls)).toHaveLength(1);
    });

    it('nothing was written under its key: the edits stay, said plainly, and saving again is offered', async () => {
      const { calls } = openEditor('docx', {
        saveAnswers: false,
        outcome: () => ({ state: 'none' }),
      });
      await editParagraph();
      await saveAnswerLost('save-doc-edits');
      await until(() => screen.queryByTestId('save-not-made') !== null);
      expect(screen.getByTestId('save-not-made').textContent).toContain(
        'has not gone through so far',
      );
      expect(unavailable(screen.getByTestId('save-doc-edits'))).toBe(false);
      expect(saves(calls)).toHaveLength(1);
    });

    it('“Check again” asks once more, and a done answer then leaves the editor', async () => {
      let known = false;
      openEditor('docx', {
        saveAnswers: false,
        outcome: () => (known ? DONE : dropped()),
      });
      await editParagraph();
      await saveAnswerLost('save-doc-edits');
      await until(() => screen.queryByTestId('save-unknown') !== null);
      known = true;
      fireEvent.click(screen.getByRole('button', { name: /Check again/ }));
      await act(async () => {
        await vi.advanceTimersByTimeAsync(2 * ASK_AGAIN_MOST_MS);
      });
      await until(() => screen.queryByTestId('save-doc-edits') === null);
      expect(screen.queryByTestId('save-doc-edits')).toBeNull();
    });

    it('a reload during “Still saving” asks the same question, about the same key', async () => {
      let known = false;
      const first = openEditor('docx', {
        saveAnswers: false,
        outcome: () => (known ? DONE : { state: 'running' }),
      });
      await editParagraph();
      vi.useFakeTimers();
      fireEvent.click(screen.getByTestId('save-doc-edits'));
      await act(async () => {
        await vi.advanceTimersByTimeAsync(ASK_AGAIN_MOST_MS);
      });
      first.unmount();
      known = true;
      const { calls } = openEditor('docx', { saveAnswers: false, outcome: () => DONE });
      await act(async () => {
        await vi.advanceTimersByTimeAsync(2 * ASK_AGAIN_MOST_MS);
      });
      // the reopened page loads, asks, and is answered as its own time moves on
      await passUntil(() => calls.some((c) => c.path === OUTCOME));
      // answered "made": the kept edits are let go, and nothing is left to save
      await passUntil(
        () =>
          screen.queryByText('The rent is 120.', { exact: false }) === null &&
          screen.queryByText('The rent is 100.') !== null,
      );
      expect((screen.getByTestId('save-doc-edits') as HTMLButtonElement).disabled).toBe(true);
      // nothing sent again after the reload: the question was asked instead
      expect(saves(calls)).toHaveLength(0);
    });

    it('a newer version of the person’s own, with the last save’s outcome unknown: says “You saved”, and comparing comes first', async () => {
      const first = openEditor('docx', { saveAnswers: false });
      await editParagraph();
      await saveAnswerLost('save-doc-edits');
      await until(() => screen.queryByTestId('save-unknown') !== null);
      first.unmount();
      // opened again: the draft's newest is Priya's own, and the server still cannot be asked
      openEditor('docx', { saveAnswers: false, head: NEWER_OWN });
      // the kept attempt is asked about first
      await until(() => screen.queryByTestId('save-checking') !== null);
      expect(screen.queryByTestId('draft-moved')).toBeNull();
      await act(async () => {
        await vi.advanceTimersByTimeAsync(2 * WRITE_TIME_LIMIT_MS + 8 * ASK_AGAIN_MOST_MS);
      });
      await until(() => screen.queryByTestId('draft-moved') !== null);
      const moved = screen.getByTestId('draft-moved');
      expect(moved.textContent).toContain(`You saved version ${NEWER.number}`);
      expect(moved.textContent).toContain('may already hold these edits');
      expect(moved.textContent).not.toMatch(/Someone|nothing was saved/);
      expect(screen.getByTestId('see-newer').className).toContain('primary');
      expect(screen.getByTestId('put-on-newer').className).not.toContain('primary');
    });
  });

  describe('edits in the editor', () => {
    it('are there on coming back to the editor, and are saved on the version they were made on', async () => {
      const first = openEditor('docx', { saveAnswers: true });
      await editParagraph();
      first.unmount();
      const { calls } = openEditor('docx', { saveAnswers: true });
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
      const first = openEditor('docx', { saveAnswers: true });
      await editParagraph();
      fireEvent.click(screen.getByTestId('save-doc-edits'));
      await until(() => first.calls.some((c) => c.path.endsWith('/doc-edits')));
      // its answer has come back once the edits it saved are no longer kept
      await until(() => !storedText().includes('The rent is 120.'));
      first.unmount();
      openEditor('docx', { saveAnswers: true });
      await until(() => screen.queryByText('The rent is 100.') !== null);
      expect(screen.queryByText('The rent is 120.', { exact: false })).toBeNull();
    });
  });

  describe('a save refused because someone else saved a version meanwhile', () => {
    const MOVED =
      'Another version was added to this draft since you started, so this was not saved. Open the newest version and make the change again.';

    it.each([
      ['docx', 'save-doc-edits'],
      ['xlsx', 'save-edits'],
    ] as const)(
      'in a %s: said once, in the editor’s words, and Save is held: the edits go on it by its own merge and save',
      async (kind, testId) => {
        let moved = false;
        openEditor(kind, {
          saveAnswers: false,
          head: () => (moved ? { ...NEWER, authorId: 'elena' } : OLD),
          save: () => {
            moved = true;
            return failing(409, MOVED, { code: 'conflict', reason: 'head_moved' })();
          },
        });
        await (kind === 'docx' ? editParagraph() : editCell());
        fireEvent.click(screen.getByTestId(testId));
        await until(() => screen.queryByTestId('put-on-newer') !== null);
        // the banner names who and what to do; the server's general advice to make the change again
        // would contradict it, so it is not said as well
        expect(said()).not.toContain('make the change again');
        expect(unavailable(screen.getByTestId(testId))).toBe(true);
        fireEvent.click(screen.getByTestId('put-on-newer'));
        await until(() => screen.queryByTestId('put-on-newer-save') !== null);
        // a plain save would be refused again: the merge's own button saves them on it
        expect(unavailable(screen.getByTestId(testId))).toBe(true);
        expect(unavailable(screen.getByTestId('put-on-newer-save'))).toBe(false);
      },
    );
  });

  /**
   * The save was made, its answer lost, and by the time the page asks, the server has let the key
   * go (kept for a day): it says nothing was written under it. The draft's newest version is the
   * person's own, made since the edits' version, so the page does not say nothing was saved, and
   * saving again is refused by the version it was made on: one save, never two.
   */
  // a reload keeps the edits only where storage works (kept-storage-modes.test.tsx)
  it.runIf(mode === 'working')(
    'the document editor, refused for a newer version and then loaded again: the edits, the newer version offered, put on it by its merge',
    async () => {
      let moved = false;
      const MOVED = 'Another version was added to this draft since you started.';
      const server: Server = {
        saveAnswers: false,
        head: () => (moved ? { ...NEWER, authorId: 'elena' } : OLD),
        save: (call: FakeCall) => {
          if ((call.body as { headVersionId: number }).headVersionId === NEWER.id) return NEWER;
          moved = true;
          return failing(409, MOVED, { reason: 'head_moved' })();
        },
      };
      const first = openEditor('docx', server);
      await editParagraph();
      fireEvent.click(screen.getByTestId('save-doc-edits'));
      await until(() => screen.queryByTestId('put-on-newer') !== null);
      first.unmount();
      reloadTab();
      keepFor(PRIYA.id);
      const again = openEditor('docx', server);
      await until(() => screen.queryByTestId('put-on-newer') !== null);
      expect(said()).toContain('The rent is 120.');
      const save = screen.getByTestId('save-doc-edits') as HTMLButtonElement;
      expect(unavailable(save)).toBe(true);
      fireEvent.click(screen.getByTestId('put-on-newer'));
      await until(() => screen.queryByTestId('put-on-newer-save') !== null);
      fireEvent.click(screen.getByTestId('put-on-newer-save'));
      await until(() => again.calls.some((c) => c.path.endsWith('/rebase')));
      expect(again.calls.find((c) => c.path.endsWith('/rebase'))?.body).toMatchObject({
        editedOn: OLD.id,
        onto: NEWER.id,
        blocks: [{ index: 0, text: 'The rent is 120.' }],
      });
      expect(saves(again.calls)).toHaveLength(0);
    },
  );

  describe('a save made whose key the server has since let go', () => {
    it.each([
      ['docx', 'save-doc-edits'],
      ['xlsx', 'save-edits'],
    ] as const)('in a %s: not said to be unsaved, and never saved twice', async (kind, testId) => {
      let made = 0;
      let outcome: unknown = null;
      const MOVED = 'Another version was added to this draft since you started.';
      openEditor(kind, {
        saveAnswers: false,
        head: () => (made ? NEWER_OWN() : OLD),
        save: (call: FakeCall) => {
          const on = (call.body as { headVersionId: number }).headVersionId;
          if (made && on !== NEWER.id) return failing(409, MOVED, { reason: 'head_moved' })();
          made += 1;
          return dropped();
        },
        outcome: () => (outcome === null ? dropped() : outcome),
      });
      await (kind === 'docx' ? editParagraph() : editCell());
      await saveAnswerLost(testId);
      await until(() => screen.queryByTestId('save-unknown') !== null);
      outcome = { state: 'none' };
      fireEvent.click(screen.getByRole('button', { name: /Check again/ }));
      await act(async () => {
        await vi.advanceTimersByTimeAsync(2 * WRITE_TIME_LIMIT_MS + 8 * ASK_AGAIN_MOST_MS);
      });
      await until(() => screen.queryByTestId('save-checking') === null);
      expect(said()).not.toContain('nothing was saved');
      const save = screen.getByTestId(testId) as HTMLButtonElement;
      if (!unavailable(save)) {
        fireEvent.click(save);
        await act(async () => {
          await vi.advanceTimersByTimeAsync(2 * WRITE_TIME_LIMIT_MS);
        });
      }
      expect(made).toBe(1);
    });
  });

  describe('the document editor by keyboard', () => {
    it('Enter on a paragraph takes the focus to its wording, to type there', async () => {
      openEditor('docx', { saveAnswers: true });
      await until(() => screen.queryByText('The rent is 100.') !== null);
      const paragraph = screen
        .getByText('The rent is 100.')
        .closest('[role="button"]') as HTMLElement;
      paragraph.focus();
      fireEvent.keyDown(paragraph, { key: 'Enter' });
      await until(() => screen.queryByTestId('para-editor') !== null);
      expect(document.activeElement).toBe(screen.getByTestId('para-editor'));
    });
  });

  describe('after a save takes the editor away', () => {
    it.each([
      ['docx', 'save-doc-edits'],
      ['xlsx', 'save-edits'],
    ] as const)(
      'in a %s, focus lands on the draft page’s heading, not <body>',
      async (kind, testId) => {
        openEditor(kind, { saveAnswers: true });
        await (kind === 'docx' ? editParagraph() : editCell());
        const save = screen.getByTestId(testId);
        save.focus();
        fireEvent.click(save);
        await until(
          () => screen.queryByTestId(testId) === null && document.querySelector('h1') !== null,
        );
        await until(() => document.activeElement?.tagName === 'H1');
        expect(document.activeElement?.tagName).toBe('H1');
      },
    );
  });
});
