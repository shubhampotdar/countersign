// @vitest-environment jsdom
/**
 * A save owns exactly the edits it sent. Editing stays open while its outcome is unknown; when it
 * turns out done, those edits are cleared and nothing else: edits made since stay, put on the new
 * version, and the editor says the save went through and they are not saved yet. Not made,
 * everything stays. Still unknown, everything stays and nothing is sent again.
 *
 * The table: when the person typed more (while it was sent, once the app could not tell, while it
 * was still running, or after a reload in the middle), what they did (nothing, typed another place,
 * typed the same place again, pressed Discard, typed another place then pressed Discard, put the
 * place sent back as it was, typed the same place again then pressed Undo there, or looked for
 * Undo on the place sent), and what became of the save. Every row runs for both editors, from one
 * table: both have Discard and Undo, under one rule (owned-edits.ts). While the outcome is not
 * known they take back only what was typed since: they cannot recall what was sent, and Undo is not
 * offered on a sent place nothing was typed into since. Putting a sent place back is typing, and is
 * offered as one change once the save lands. After the outcome is known, Save
 * never holds a change the person did not make. In every row nothing typed is lost, nothing is
 * saved twice, and the words are true. Run with the browser's storage working and full (the
 * column after a reload runs with storage working: full, the reload loses what only the page held,
 * as the page had said).
 */
import { cleanup, fireEvent, render, screen } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { WorkbookModel } from '../../src/engine/browser';
import { App } from '../../src/web/App';
import { keepFor } from '../../src/web/kept';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi, notYet, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import draft from './fixtures/drafts-5.json';
import { drawnCell, layOutGrids } from './grid-layout';
import { INSTANCE, PRIYA } from './instances';
import { unavailable } from './unavailable';
import { freshTab, reloadTab } from './storage-modes';
import { passTime, passUntil } from './page-clock';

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
  authorId: PRIYA.id,
};
const KEY = 'attempt-0001-of-the-test';

layOutGrids({ viewPx: 400, rows: 15 });

/** Two places to type in each kind of file, and what the version shows there to begin with. */
const ORIGINAL = ['1100', '2200'];
function book(values: readonly string[]): WorkbookModel {
  return {
    sheets: [
      {
        name: 'Inputs',
        rowCount: 10,
        colCount: 4,
        cells: Object.fromEntries(
          values.map((text, i) => [`${i + 1}:1`, { r: i + 1, c: 1, value: Number(text), text }]),
        ),
      },
    ],
  };
}
const doc = (
  values: readonly string[],
): { blocks: { index: number; kind: string; text: string }[] } => ({
  blocks: values.map((text, index) => ({
    index,
    kind: 'p',
    text: `Clause ${index + 1}: ${text}.`,
  })),
});

type Kind = 'xlsx' | 'docx';
type When = 'sending' | 'cannot tell' | 'still running' | 'reloaded';
type Since =
  | 'nothing'
  | 'another place'
  | 'the same place again'
  | 'Discard'
  | 'another place, then Discard'
  | 'the place sent put back'
  | 'the same place again, then Undo'
  | 'Undo on the place sent';
type Outcome = 'done' | 'not made' | 'still unknown';

/** The value typed first (and saved), and what is typed after. */
const FIRST = '4242';
const AGAIN = '4343';
const OTHER = '5151';

/** What the server holds and answers, as each test moves it along. */
interface Server {
  /** the browser's request to save, held until the test lets its answer be lost */
  loseAnswer: () => void;
  /** what GET /idempotency/:key says now */
  outcome: 'running' | 'none' | 'done' | 'unreachable';
  calls: FakeCall[];
}

function savePath(kind: Kind): string {
  return `/drafts/${DRAFT_ID}/${kind === 'docx' ? 'doc-edits' : 'edits'}`;
}

/** Opens the editor on a server that holds the first save's answer, then loses it. */
function serve(kind: Kind, server: Partial<Server> = {}): Server {
  let release = notYet;
  const state: Server = {
    loseAnswer: () => release(),
    outcome: 'unreachable',
    calls: [],
    ...server,
  };
  const file = { ...draft.file, kind };
  const view = (version: typeof OLD, values: readonly string[]): unknown =>
    kind === 'docx'
      ? { kind, version, model: doc(values) }
      : { kind, version, model: book(values) };
  let saves = 0;
  const api = fakeApi({
    '/instance': INSTANCE,
    '/me': PRIYA,
    '/bootstrap': bootstrap,
    [`/drafts/${DRAFT_ID}`]: () => ({
      ...draft,
      file,
      access: MAY_EDIT,
      head: state.outcome === 'done' ? NEWER : OLD,
    }),
    [`/versions/${OLD.id}/view`]: view(OLD, ORIGINAL),
    // the version the first save made: the first place as typed first
    [`/versions/${NEWER.id}/view`]: view(NEWER, [FIRST, ORIGINAL[1]]),
    [savePath(kind)]: () => {
      saves += 1;
      // any save after the first is answered at once
      if (saves > 1) return { ...NEWER, id: NEWER.id + 1, number: NEWER.number + 1 };
      return new Promise((_resolve, reject) => {
        release = () => reject(new TypeError('Failed to fetch'));
      });
    },
    [`/idempotency/${KEY}`]: () => {
      if (state.outcome === 'unreachable') throw new TypeError('Failed to fetch');
      if (state.outcome === 'done')
        return { state: 'done', status: 201, body: NEWER, canOpen: true };
      return { state: state.outcome };
    },
  });
  state.calls = api.calls;
  return state;
}

/** The page open now, closed after each case even when the case did not finish. */
let opened: (() => void) | null = null;
function open(): () => void {
  const { unmount } = render(
    <MemoryRouter initialEntries={[`/d/${DRAFT_ID}/edit`]}>
      <ToastProvider>
        <App />
      </ToastProvider>
    </MemoryRouter>,
  );
  opened = unmount;
  return () => {
    opened = null;
    unmount();
  };
}

/** Types `text` into place 0 or 1 of the file. */
async function typeAt(kind: Kind, place: 0 | 1, text: string): Promise<void> {
  if (kind === 'xlsx') {
    await passUntil(() => screen.queryByTestId('formula-input') !== null);
    fireEvent.click(drawnCell(place + 1, 1));
    const bar = screen.getByTestId('formula-input');
    fireEvent.change(bar, { target: { value: text } });
    fireEvent.keyDown(bar, { key: 'Enter' });
    return;
  }
  await passUntil(() => screen.queryAllByText(new RegExp(`^Clause ${place + 1}:`)).length > 0);
  // the paragraph itself, not the box its wording is edited in
  fireEvent.click(screen.getByText(new RegExp(`^Clause ${place + 1}:`), { ignore: 'textarea' }));
  fireEvent.change(screen.getByTestId('para-editor'), {
    target: { value: `Clause ${place + 1}: ${text}.` },
  });
}

const saveButton = (kind: Kind): HTMLButtonElement =>
  screen.getByTestId(kind === 'docx' ? 'save-doc-edits' : 'save-edits') as HTMLButtonElement;

/** What a save sent, as place → text typed there. */
function sent(kind: Kind, call: FakeCall | undefined): Record<number, string> {
  const body = call?.body as
    | { edits?: { addr: string; input: string }[]; blocks?: { index: number; text: string }[] }
    | undefined;
  if (kind === 'xlsx') {
    return Object.fromEntries(
      (body?.edits ?? []).map((e) => [Number(e.addr.slice(1)) - 1, e.input]),
    );
  }
  return Object.fromEntries(
    (body?.blocks ?? []).map((b) => [b.index, b.text.replace(/^Clause \d+: |\.$/g, '')]),
  );
}
const headOf = (call: FakeCall | undefined): unknown =>
  (call?.body as { headVersionId?: number } | undefined)?.headVersionId;

/** What is typed after the first save was sent, by place. */
function typedSince(what: Since): Record<number, string> {
  if (what === 'another place' || what === 'another place, then Discard') return { 1: OTHER };
  if (what === 'the same place again' || what === 'the same place again, then Undo')
    return { 0: AGAIN };
  if (what === 'the place sent put back') return { 0: ORIGINAL[0] };
  return {};
}

/** What is left to save once the first save is known done: what the person changed since. */
function since(what: Since): Record<number, string> {
  return what.includes('Discard') || what.includes('Undo') ? {} : typedSince(what);
}

/** What the editor holds at the first place, whatever became of the save. */
function firstPlace(what: Since): string {
  return since(what)[0] ?? FIRST;
}

const said = (): string => document.body.textContent ?? '';
const KINDS: Kind[] = ['xlsx', 'docx'];
const WHENS: When[] = ['sending', 'cannot tell', 'still running', 'reloaded'];
const SINCES: Since[] = [
  'nothing',
  'another place',
  'the same place again',
  'Discard',
  'another place, then Discard',
  'the place sent put back',
  'the same place again, then Undo',
  'Undo on the place sent',
];
/** Chooses place 0 in the editor, where its Undo is offered. */
const CHOOSE_FIRST: Record<Kind, () => void> = {
  xlsx: () => fireEvent.click(drawnCell(1, 1)),
  docx: () => fireEvent.click(screen.getByText(/^Clause 1:/, { ignore: 'textarea' })),
};
/** Undo for the place chosen, as each editor words it. */
const UNDO_NAME: Record<Kind, RegExp> = {
  xlsx: /Undo changes to this cell/,
  docx: /Undo changes to this paragraph/,
};
const OUTCOMES: Outcome[] = ['done', 'not made', 'still unknown'];
/**
 * Every row with storage working, and with it full: inside the page nothing changes. A reload with
 * storage full loses what only the page held, as the page said (kept-storage-modes.test.tsx), so
 * that column runs with storage working only.
 */
const MODES = ['working', 'full'] as const;
const ROWS = MODES.flatMap((mode) =>
  KINDS.flatMap((kind) =>
    WHENS.filter((when) => mode === 'working' || when !== 'reloaded').flatMap((when) =>
      SINCES.flatMap((typed) => OUTCOMES.map((outcome) => ({ mode, kind, when, typed, outcome }))),
    ),
  ),
);

// each case starts clean, whatever the one before left: a case cut short by its timeout does
// not reach its own close, and its page, timers, answers and storage must not reach the next
beforeEach(() => {
  freshTab();
  keepFor(null);
  vi.spyOn(crypto, 'randomUUID').mockReturnValue(KEY);
  // the page's clock moves only when the test moves it (until, passTime), not with the machine's
  vi.useFakeTimers();
});
afterEach(() => {
  opened?.();
  opened = null;
  cleanup();
  vi.clearAllTimers();
  vi.useRealTimers();
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
  keepFor(null);
});

/** Long enough for the app to ask every time it will and give up. */
const GIVE_UP_MS = 10 * 60_000;

/** The rows of one editor, without its name: the same list for both. */
const rowsOf = (kind: Kind): string[] =>
  ROWS.filter((row) => row.kind === kind).map(
    (row) => `${row.mode} ${row.when} ${row.typed} ${row.outcome}`,
  );

it('runs every row for both editors', () => {
  expect(rowsOf('docx')).toEqual(rowsOf('xlsx'));
  expect(rowsOf('xlsx').length).toBeGreaterThan(0);
});

describe.each(ROWS)(
  'storage $mode, $kind: typed $typed, $when; the save was $outcome',
  ({ mode, kind, when, typed, outcome }) => {
    it('loses nothing typed, saves nothing twice, and says what is so', async () => {
      freshTab(mode);
      keepFor(PRIYA.id);
      const server = serve(kind);
      let close = open();
      await typeAt(kind, 0, FIRST);
      fireEvent.click(saveButton(kind));
      await passUntil(() => server.calls.some((c) => c.path === savePath(kind)));
      const typeSince = async (): Promise<void> => {
        for (const [place, text] of Object.entries(typedSince(typed)))
          await typeAt(kind, Number(place) as 0 | 1, text);
        if (typed.includes('Undo')) {
          CHOOSE_FIRST[kind]();
          const undo = screen.queryByRole('button', { name: UNDO_NAME[kind] });
          if (typed === 'Undo on the place sent') {
            // nothing typed there since: there is nothing Undo may take back
            expect(undo).toBeNull();
          } else {
            expect(undo?.textContent).toContain('since saving');
            if (undo) fireEvent.click(undo);
          }
        }
        if (typed.includes('Discard')) {
          // while the outcome is not known, Discard says it takes back only what was typed since
          const discard = screen.getByRole('button', { name: /Discard/ });
          expect(discard.textContent).toContain('since');
          fireEvent.click(discard);
        }
      };

      if (when === 'sending') {
        await typeSince();
        server.outcome =
          outcome === 'done' ? 'done' : outcome === 'not made' ? 'none' : 'unreachable';
        server.loseAnswer();
        await passTime(GIVE_UP_MS);
      } else if (when === 'still running') {
        server.outcome = 'running';
        server.loseAnswer();
        await passTime(1500);
        await passUntil(() => /Still saving/.test(said()));
        await typeSince();
        server.outcome =
          outcome === 'done' ? 'done' : outcome === 'not made' ? 'none' : 'unreachable';
        await passTime(GIVE_UP_MS);
      } else {
        // the app cannot tell: no answer, and the question cannot be asked
        server.loseAnswer();
        await passTime(GIVE_UP_MS);
        await passUntil(() => screen.queryByTestId('save-unknown') !== null);
        await typeSince();
        server.outcome =
          outcome === 'done' ? 'done' : outcome === 'not made' ? 'none' : 'unreachable';
        if (when === 'reloaded') {
          close();
          reloadTab();
          keepFor(PRIYA.id);
          close = open();
          // the page loads again and asks after the save it kept: the time passes after that
          await passUntil(() => /Still saving/.test(said()));
        } else {
          fireEvent.click(screen.getByRole('button', { name: /Check again/ }));
        }
        await passTime(GIVE_UP_MS);
      }
      await passUntil(() => !/Still saving/.test(said()));

      const firstSaves = server.calls.filter((c) => c.path === savePath(kind));
      // nothing is sent again while its outcome is being found out
      expect(firstSaves).toHaveLength(1);
      const more = since(typed);
      const typedMore = Object.keys(more).length > 0;

      if (outcome === 'done' && !typedMore) {
        // as after its own answer: the editor leaves for the draft
        await passUntil(
          () => screen.queryByTestId(kind === 'docx' ? 'save-doc-edits' : 'save-edits') === null,
        );
        expect(screen.queryByTestId('save-done-since')).toBeNull();
        close();
        return;
      }
      if (outcome === 'done') {
        // the save went through; what was typed since stays, on the new version, not saved yet
        await passUntil(() => screen.queryByTestId('save-done-since') !== null);
        expect(screen.getByTestId('save-done-since').textContent).toContain(
          `version ${NEWER.number}`,
        );
        await passUntil(() => !unavailable(saveButton(kind)));
        fireEvent.click(saveButton(kind));
        await passUntil(() => server.calls.filter((c) => c.path === savePath(kind)).length === 2);
        const second = server.calls.filter((c) => c.path === savePath(kind))[1];
        // only what was typed since, on the version the first save made: the first is not saved twice
        expect(sent(kind, second)).toEqual(more);
        expect(headOf(second)).toBe(NEWER.id);
        close();
        return;
      }
      if (
        outcome === 'not made' &&
        Object.keys(since(typed)).length &&
        since(typed)[0] === ORIGINAL[0]
      ) {
        // nothing written, and the one place typed is back as it was: nothing to save
        await passUntil(() => screen.queryByTestId('save-not-made') !== null);
        await passTime(100);
        expect(unavailable(saveButton(kind))).toBe(true);
        close();
        return;
      }
      if (outcome === 'not made') {
        await passUntil(() => screen.queryByTestId('save-not-made') !== null);
        expect(said()).toContain('has not gone through so far');
        await passUntil(() => !unavailable(saveButton(kind)));
        fireEvent.click(saveButton(kind));
        await passUntil(() => server.calls.filter((c) => c.path === savePath(kind)).length === 2);
        const again = server.calls.filter((c) => c.path === savePath(kind))[1];
        // everything typed, first and since, goes in the one save
        expect(sent(kind, again)).toEqual({ 0: FIRST, ...more });
        expect(headOf(again)).toBe(OLD.id);
        close();
        return;
      }
      // still unknown: said so, everything typed is there, and Save waits
      await passUntil(() => screen.queryByTestId('save-unknown') !== null);
      expect(said()).not.toContain('nothing was saved');
      expect(unavailable(saveButton(kind))).toBe(true);
      if (kind === 'xlsx') {
        fireEvent.click(drawnCell(1, 1));
        expect((screen.getByTestId('formula-input') as HTMLInputElement).value).toBe(
          firstPlace(typed),
        );
      } else {
        expect(said()).toContain(`Clause 1: ${firstPlace(typed)}.`);
      }
      close();
    });
  },
);
