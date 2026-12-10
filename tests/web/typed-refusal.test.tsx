// @vitest-environment jsdom
/**
 * Typed input the engine will not read is refused (400 `invalid_request`) in one sentence that
 * names the cell and ends with what to type. The editor says that sentence beside the cell, keeps
 * what was typed there to correct, keeps every other edit, and holds Save until the cell changes.
 * The sentences here are the engine's own (engine/xlsx/edits.ts, values.ts).
 */
import { act, fireEvent, render, screen } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { WorkbookModel } from '../../src/engine/browser';
import { App } from '../../src/web/App';
import { ApiError } from '../../src/web/api/client';
import { keepFor } from '../../src/web/kept';
import { ToastProvider } from '../../src/web/toast';
import { customValueRefusal, typedRefusal } from '../../src/web/typed-refusal';
import { failing, fakeApi, type FakeCall } from './fake-api';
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
  ],
};

/** The engine's three refusals of an edit, for cell B2 of Inputs. */
const REFUSALS = [
  {
    typed: '3/4/2024',
    words:
      'Cannot set Inputs!B2: “3/4/2024” could be 2024-03-04 or 2024-04-03, and a date is not guessed: type it as 2024-03-04 or 2024-04-03.',
  },
  {
    typed: '1.2.3,4',
    words:
      'Cannot set Inputs!B2: “1.2.3,4” is written like a number but in none of the forms read, and a number is not guessed: type a number as 1234.5, 1,234.5, -1234.5, (1,234.5), $1,234.5, 1.5E+3 or 50%, or put an apostrophe first to keep it as text.',
  },
  {
    typed: '25:61',
    words:
      'Cannot set Inputs!B2: “25:61” is not a time: hours run from 0 to 23 (from 1 to 12 with AM or PM), minutes and seconds from 0 to 59; type a time as 9:30, 9:30:15 or 9:30 PM.',
  },
  {
    typed: '1e400',
    words:
      'Cannot set Inputs!B2: “1e400” is beyond the largest number Excel holds, 1.79769313486232E+308 either side of 0.',
  },
];

layOutGrids({ viewPx: 400, rows: 15 });
beforeEach(() => {
  freshTab();
  keepFor(PRIYA.id);
});
afterEach(() => vi.restoreAllMocks());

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

function openEditor(words: string): FakeCall[] {
  const api = fakeApi({
    '/instance': INSTANCE,
    '/me': PRIYA,
    '/bootstrap': bootstrap,
    [`/drafts/${DRAFT_ID}`]: { ...draft, file: { ...draft.file, kind: 'xlsx' }, access: MAY_EDIT },
    [`/versions/${draft.head.id}/view`]: { kind: 'xlsx', version: draft.head, model: BOOK },
    [`/drafts/${DRAFT_ID}/edits`]: failing(400, words, { code: 'invalid_request' }),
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

function type(r: number, c: number, text: string): void {
  fireEvent.click(drawnCell(r, c));
  const bar = screen.getByTestId('formula-input');
  fireEvent.change(bar, { target: { value: text } });
  fireEvent.keyDown(bar, { key: 'Enter' });
}

const bar = (): HTMLInputElement => screen.getByTestId('formula-input');
const saveButton = (): HTMLButtonElement => screen.getByTestId('save-edits');

describe('a save refused for what was typed into one cell', () => {
  it.each(REFUSALS)(
    '“$typed”: said beside the cell, kept to correct, other edits kept',
    async ({ typed, words }) => {
      openEditor(words);
      await until(() => screen.queryByTestId('formula-input') !== null);
      type(1, 1, '4242');
      type(2, 2, typed);
      fireEvent.click(saveButton());
      await until(() => screen.queryByTestId('cell-refused') !== null);
      const said = screen.getByTestId('cell-refused');
      expect(said.textContent).toContain(words);
      // beside the cell: the refused cell is selected, with what was typed, described by the words
      expect(bar().value).toBe(typed);
      expect(bar().getAttribute('aria-describedby')).toBe(said.id);
      expect(document.activeElement).toBe(bar());
      // the other edit is kept, and both still count
      expect(saveButton().textContent).toContain('2 changes');
      // sending it as it stands would be refused the same way
      expect(saveButton().disabled).toBe(true);
      expect(said.closest('.toasts')).toBeNull();
    },
  );

  it('correcting the cell takes the words away and lets the save go again', async () => {
    const calls = openEditor(REFUSALS[0].words);
    await until(() => screen.queryByTestId('formula-input') !== null);
    type(1, 1, '4242');
    type(2, 2, '3/4/2024');
    fireEvent.click(saveButton());
    await until(() => screen.queryByTestId('cell-refused') !== null);
    fireEvent.change(bar(), { target: { value: '2024-03-04' } });
    fireEvent.keyDown(bar(), { key: 'Enter' });
    expect(screen.queryByTestId('cell-refused')).toBeNull();
    expect(saveButton().disabled).toBe(false);
    fireEvent.click(saveButton());
    await until(() => calls.filter((c) => c.method === 'POST').length === 2);
    const sent = calls.filter((c) => c.method === 'POST')[1].body as {
      edits: { addr: string; input: string }[];
    };
    expect(sent.edits.map((e) => [e.addr, e.input])).toEqual(
      expect.arrayContaining([
        ['A1', '4242'],
        ['B2', '2024-03-04'],
      ]),
    );
  });
});

/** a refusal as the client makes it from the server's answer */
function refused(message: string, status = 400, code = 'invalid_request'): ApiError {
  return new ApiError(message, 'refused', status, { code, error: message });
}

describe('reading the refusal', () => {
  it('finds the cell in an edit’s refusal, and in a custom value’s, even on a sheet named with “!”', () => {
    expect(typedRefusal(refused(REFUSALS[0].words))).toMatchObject({ sheet: 'Inputs', addr: 'B2' });
    expect(
      typedRefusal(refused('Cannot set Q1! Plan!AB12: “1/2” is …: type it as 0.5.')),
    ).toMatchObject({ sheet: 'Q1! Plan', addr: 'AB12' });
    expect(
      customValueRefusal(
        refused('The value typed for Sheet1!B6: “3/4/2024” could be 2024-03-04 or 2024-04-03.'),
      ),
    ).toMatchObject({ sheet: 'Sheet1', addr: 'B6' });
  });

  it('leaves other refusals alone', () => {
    expect(typedRefusal(refused('Cannot insert row 3 of Inputs: past the last row.'))).toBeNull();
    expect(typedRefusal(refused(REFUSALS[0].words, 409, 'conflict'))).toBeNull();
    expect(customValueRefusal(refused(REFUSALS[0].words))).toBeNull();
  });
});
