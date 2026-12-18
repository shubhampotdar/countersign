/**
 * A window of one sheet of a version: the cells of some rows and columns, with the sheet's size
 * and every sheet's name, so a page draws what is in view without holding the whole workbook.
 * Access is checked first; a window is bounded, and so is every text in it, naming the cells and
 * notes it cut. One cell's whole text is read on its own, up to Excel's own cap.
 */
import { readFileSync } from 'node:fs';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { TEXT_SHOWN, WINDOW_CELLS, WINDOW_COLS, WINDOW_ROWS } from '../../src/shared/api/bounds';
import { CELL_TEXT_MOST } from '../../src/shared/api/versions';
import { cellText as cellTextTask, sheetWindow } from '../../src/server/work/tasks/files';
import type { WorkContext } from '../../src/server/work/tasks/context';
import { makeXlsx } from '../helpers';
import {
  ApiClient,
  openTestServices,
  startTestServer,
  type TestServer,
  type TestServices,
  PATIENT_TEST_MS,
} from './harness';

let s: TestServices;
let server: TestServer;
let ana: ApiClient;
let out: ApiClient;
let ws = 0;
/** a version of a 400-row, 60-column sheet "Big" after a small "Notes" */
let big = 0;

const PASSWORD = 'a long password';
const ROWS = 400;
const COLS = 60;
const LONG = 'L'.repeat(TEXT_SHOWN * 5);

async function account(id: string): Promise<ApiClient> {
  s.db.users.insertAccount({
    id,
    name: id,
    title: '',
    team: '',
    initials: id[0].toUpperCase(),
    color: '#000',
    email: `${id}@example.com`,
    role: 'member',
    passwordHash: await s.identity.passwords.hash(PASSWORD),
  });
  const client = new ApiClient(server);
  await client.call('POST', '/auth/sign-in', {
    json: { email: `${id}@example.com`, password: PASSWORD },
  });
  return client;
}

beforeAll(async () => {
  s = openTestServices();
  server = await startTestServer(s);
  ana = await account('ana');
  out = await account('out');
  ws = s.wf.createWorkspace('W', '', { members: { ana: 'owner' } }).id;
  s.wf.createWorkspace('Other', '', { members: { out: 'owner' } });
  const rows = Array.from({ length: ROWS }, (_, r) =>
    Array.from({ length: COLS }, (__, c) => (r === 200 && c === 30 ? LONG : `R${r + 1}C${c + 1}`)),
  );
  rows[0][59] = '=A1&B1';
  const file = await s.wf.addFile(
    ws,
    'Big.xlsx',
    await makeXlsx({ Notes: [['a note']], Big: rows }),
    'ana',
  );
  big = file.mainVersionId;
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  await s.close();
}, PATIENT_TEST_MS);

interface Cell {
  r: number;
  c: number;
  value: unknown;
  text?: string;
  formula?: string;
}
interface Window {
  kind: 'xlsx';
  version: { id: number };
  sheets: { name: string; rowCount: number; colCount: number }[];
  sheet: { name: string; rowCount: number; colCount: number };
  window: { row: number; rows: number; col: number; cols: number };
  cells: Cell[];
  clipped?: true;
  clippedCells?: string[];
  clippedNotes?: string[];
}

const at = (version: number, query: string, as = ana) =>
  as.call('GET', `/versions/${version}/sheet-window?${query}`);

describe('a window of a sheet', () => {
  it('holds the cells of its rows and columns, and the size of the whole sheet', async () => {
    const reply = await at(big, 'sheet=Big&row=101&rows=50&col=5&cols=10');
    expect(reply.status, JSON.stringify(reply.json).slice(0, 300)).toBe(200);
    const w = reply.json as Window;
    expect(w.kind).toBe('xlsx');
    expect(w.version.id).toBe(big);
    expect(w.sheets.map((x) => x.name)).toEqual(['Notes', 'Big']);
    expect(w.sheet).toMatchObject({ name: 'Big', rowCount: ROWS, colCount: COLS });
    expect(w.window).toEqual({ row: 101, rows: 50, col: 5, cols: 10 });
    expect(w.cells).toHaveLength(50 * 10);
    expect(w.cells.every((x) => x.r >= 101 && x.r <= 150 && x.c >= 5 && x.c <= 14)).toBe(true);
    expect(w.cells.find((x) => x.r === 101 && x.c === 5)?.value).toBe('R101C5');
    expect(w.clipped).toBeUndefined();
    expect(w.clippedCells).toBeUndefined();
    // a fraction of what the whole workbook is
    const whole = await ana.call('GET', `/versions/${big}/view`);
    expect(reply.bytes.length * 20).toBeLessThan(whole.bytes.length);
  });

  it('keeps formulas, and stops at the end of the sheet', async () => {
    const w = (await at(big, 'sheet=Big&row=391&rows=50&col=55&cols=10')).json as Window;
    expect(w.window).toEqual({ row: 391, rows: 10, col: 55, cols: 6 });
    expect(w.cells).toHaveLength(10 * 6);
    const top = (await at(big, 'sheet=Big&row=1&rows=1&col=60&cols=1')).json as Window;
    expect(top.cells[0]).toMatchObject({ r: 1, c: 60, formula: 'A1&B1' });
    // past the end: nothing, and the sheet's size says why
    const past = (await at(big, 'sheet=Big&row=500&rows=10&col=1&cols=10')).json as Window;
    expect(past.cells).toEqual([]);
    expect(past.window.rows).toBe(0);
  });

  it('clips a long text, and says so', async () => {
    const w = (await at(big, 'sheet=Big&row=201&rows=1&col=31&cols=1')).json as Window;
    expect(w.clipped).toBe(true);
    expect(w.clippedCells).toEqual(['201:31']);
    expect(w.clippedNotes).toBeUndefined();
    const cell = w.cells[0];
    expect([...String(cell.value)].length).toBeLessThanOrEqual(TEXT_SHOWN);
    expect([...String(cell.text)].length).toBeLessThanOrEqual(TEXT_SHOWN);
  });

  it('defaults to the first sheet from its top left', async () => {
    const w = (await at(big, '')).json as Window;
    expect(w.sheet.name).toBe('Notes');
    expect(w.window).toMatchObject({ row: 1, col: 1 });
    expect(w.cells.map((x) => x.value)).toEqual(['a note']);
  });

  it('refuses a window too large, a sheet not there, and a document', async () => {
    expect((await at(big, `sheet=Big&rows=${WINDOW_ROWS + 1}`)).status).toBe(400);
    expect((await at(big, `sheet=Big&cols=${WINDOW_COLS + 1}`)).status).toBe(400);
    const square = Math.ceil(Math.sqrt(WINDOW_CELLS + 1));
    if (square <= WINDOW_ROWS && square <= WINDOW_COLS) {
      expect((await at(big, `sheet=Big&rows=${square}&cols=${square}`)).status).toBe(400);
    }
    expect((await at(big, 'sheet=Big&row=0')).status).toBe(400);
    expect((await at(big, 'sheet=Nope')).status).toBe(404);
    const doc = await s.wf.addFile(
      ws,
      'Lease.docx',
      readFileSync('examples/Office Lease - as sent to tenant.docx'),
      'ana',
    );
    expect((await at(doc.mainVersionId, '')).status).toBe(400);
  });

  it('is shown to members only, and says nothing more to anyone else', async () => {
    const outsider = await at(big, 'sheet=Big', out);
    expect(outsider.status).toBe(404);
    expect((await at(big, 'sheet=Nope', out)).status).toBe(404);
    expect((await at(999_999, '')).status).toBe(404);
  });
});

/** One cell of a version, its whole text: `sheet`, `row` and `col` as the query has them. */
const cellText = (version: number, query: string, as = ana) =>
  as.call('GET', `/versions/${version}/cell-text?${query}`);

interface CellText {
  cell: Cell | null;
  note: string | null;
  noteAuthor: string | null;
  clipped?: true;
}

describe('one cell’s whole text', () => {
  it('is the cell a window cut, whole, in the window’s own shape', async () => {
    const reply = await cellText(big, 'sheet=Big&row=201&col=31');
    expect(reply.status, JSON.stringify(reply.json).slice(0, 300)).toBe(200);
    const answer = reply.json as CellText;
    expect(answer.cell).toMatchObject({ r: 201, c: 31, value: LONG, text: LONG });
    expect(answer).toMatchObject({ note: null, noteAuthor: null });
    expect(answer.clipped).toBeUndefined();
    // a formula, and the first sheet when none is named
    const formula = (await cellText(big, 'sheet=Big&row=1&col=60')).json as CellText;
    expect(formula.cell).toMatchObject({ formula: 'A1&B1' });
    const first = (await cellText(big, 'row=1&col=1')).json as CellText;
    expect(first.cell?.value).toBe('a note');
  });

  it('refuses an empty cell, one past the sheet, a sheet not there, and a document', async () => {
    expect((await cellText(big, 'sheet=Notes&row=5&col=5')).status).toBe(404);
    expect((await cellText(big, 'sheet=Big&row=401&col=1')).status).toBe(404);
    expect((await cellText(big, 'sheet=Nope&row=1&col=1')).status).toBe(404);
    expect((await cellText(big, 'sheet=Big&row=0&col=1')).status).toBe(400);
    expect((await cellText(big, 'sheet=Big&row=1')).status).toBe(400);
    const doc = await s.wf.addFile(
      ws,
      'Lease two.docx',
      readFileSync('examples/Office Lease - as sent to tenant.docx'),
      'ana',
    );
    expect((await cellText(doc.mainVersionId, 'row=1&col=1')).status).toBe(400);
  });

  it('is read by members only, and says nothing more to anyone else', async () => {
    expect((await cellText(big, 'sheet=Big&row=1&col=1', out)).status).toBe(404);
    expect((await cellText(999_999, 'row=1&col=1')).status).toBe(404);
  });
});

describe('a window’s notes', () => {
  it('name the notes it cut, apart from the cells', async () => {
    const book = {
      sheets: [
        {
          name: 'S',
          rowCount: 2,
          colCount: 2,
          cells: { '1:1': { r: 1, c: 1, value: 'short' } },
          notes: { '1:1': LONG, '2:2': 'a short note' },
          noteAuthors: { '2:2': 'Ana' },
        },
      ],
    };
    const ctx = { models: { model: () => Promise.resolve(book) } } as unknown as WorkContext;
    const w = await sheetWindow(ctx, { kind: 'xlsx', blob: 'b', row: 1, rows: 2, col: 1, cols: 2 });
    expect(w).toMatchObject({ clipped: true, clippedNotes: ['1:1'] });
    expect(w).not.toHaveProperty('clippedCells');
  });
});

describe('one cell’s whole text past Excel’s cap', () => {
  it('stops at the cap, and says so, for a note or formula another program wrote longer', async () => {
    // the engine refuses a longer string value on reading; formulas and notes it leaves be
    const book = {
      sheets: [
        {
          name: 'S',
          rowCount: 1,
          colCount: 1,
          cells: { '1:1': { r: 1, c: 1, value: 1, formula: 'A'.repeat(CELL_TEXT_MOST + 10) } },
          notes: { '1:1': 'N'.repeat(CELL_TEXT_MOST * 3) },
        },
      ],
    };
    const ctx = { models: { model: () => Promise.resolve(book) } } as unknown as WorkContext;
    const answer = await cellTextTask(ctx, { kind: 'xlsx', blob: 'b', row: 1, col: 1 });
    expect(answer).toMatchObject({ clipped: true, noteAuthor: null });
    if (answer.refused !== undefined) throw new Error(answer.refused);
    expect([...String(answer.cell?.formula)].length).toBe(CELL_TEXT_MOST);
    expect([...String(answer.note)].length).toBe(CELL_TEXT_MOST);
    // a note on an empty cell: the note, and no cell
    const onlyNote = { sheets: [{ ...book.sheets[0], cells: {}, notes: { '1:1': 'short' } }] };
    const plain = { models: { model: () => Promise.resolve(onlyNote) } } as unknown as WorkContext;
    expect(await cellTextTask(plain, { kind: 'xlsx', blob: 'b', row: 1, col: 1 })).toEqual({
      cell: null,
      note: 'short',
      noteAuthor: null,
    });
  });
});
