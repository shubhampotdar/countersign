// @vitest-environment jsdom
/**
 * The merged file as a diff before merging (getMergedDiff): what merging with the decisions so far
 * would change on Main, or what Main brings to the draft. A workbook comes a sheet at a time; the
 * cells a decision wrote are marked as the person's decision; conflicts not decided yet are said to
 * show Main's value for now; an answer for other decisions than the page's is never shown; and the
 * cell details trace nothing, since the preview holds one sheet, not the whole workbook.
 */
import { act, fireEvent, render, screen, within } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { beforeAll, describe, expect, it } from 'vitest';
import type { DocModel, WorkbookModel } from '../../src/engine/browser';
import { diffDocs } from '../../src/engine/docx/diff';
import { diffWorkbooks } from '../../src/engine/xlsx/diff';
import { decisionsToken, type MergedDiff } from '../../src/shared/api/change-requests';
import type { MergeConflict } from '../../src/shared/api/engine';
import { App } from '../../src/web/App';
import { MergedFilePreview } from '../../src/web/pages/merge/MergedFilePreview';
import { ToastProvider } from '../../src/web/toast';
import { failing, fakeApi, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import crFixture from './fixtures/change-requests-5.json';
import { layOutGrids } from './grid-layout';
import { INSTANCE, PRIYA } from './instances';
import { forDecisions, type PreviewParts } from './merge-preview-answer';
import { model } from '../helpers';

layOutGrids({ viewPx: 400, rows: 15 });

const CR = 7;
const PATH = `/change-requests/${CR}/merged-diff`;

let main: WorkbookModel;
let merged: WorkbookModel;
let otherMain: WorkbookModel;
let otherMerged: WorkbookModel;
beforeAll(async () => {
  main = await model({
    Inputs: [
      ['Item', 'Value'],
      ['Rent', 100],
      ['Opex', 40],
    ],
  });
  // the draft's Opex, and Rent as a decision chose
  merged = await model({
    Inputs: [
      ['Item', 'Value'],
      ['Rent', 120],
      ['Opex', 45],
    ],
  });
  otherMain = await model({ Costs: [['Cost'], [1]] });
  otherMerged = await model({ Costs: [['Cost'], [2]] });
});

interface Ask {
  resolutions: Record<string, string>;
  against: 'main' | 'draft';
  sheet?: string;
}

function workbookAnswer(ask: Ask, extra: Partial<MergedDiff> = {}): MergedDiff {
  const costs = ask.sheet === 'Costs';
  const [before, after] = costs ? [otherMain, otherMerged] : [main, merged];
  const decided = 'rent' in ask.resolutions;
  return {
    kind: 'xlsx',
    diff: diffWorkbooks(before, after) as never,
    before,
    after,
    mainVersionId: 30,
    draftVersionId: 31,
    against: ask.against,
    decisions: decisionsToken(ask.resolutions),
    unresolved: decided ? 0 : 1,
    sheets: [
      { name: 'Inputs', status: 'modified', changes: 2 },
      { name: 'Costs', status: 'modified', changes: 1 },
    ],
    sheet: costs ? 'Costs' : 'Inputs',
    decided: decided && !costs ? [{ conflictId: 'rent', sheet: 'Inputs', cells: ['B2'] }] : [],
    undecided: !decided && !costs ? [{ conflictId: 'rent', sheet: 'Inputs', cells: ['B2'] }] : [],
    unplaced: [],
    unplacedCount: 0,
    outputs: null,
    notRecalculated: [],
    ...extra,
  } as MergedDiff;
}

const asked = (calls: FakeCall[]): Ask[] =>
  calls.filter((c) => c.path === PATH).map((c) => c.body as Ask);

const realSetTimeout = globalThis.setTimeout;
async function until(seen: () => boolean): Promise<void> {
  for (let step = 0; step < 200 && !seen(); step += 1) {
    await act(async () => {
      await new Promise((resolve) => {
        realSetTimeout(resolve, 10);
      });
    });
  }
}

function open(): void {
  fireEvent.click(screen.getByTestId('merged-preview-open'));
}

/** a cell of the merged file as drawn; null while no grid is drawn (an answer on its way) */
const cell = (r: number, c: number): HTMLElement =>
  document.querySelector<HTMLElement>(
    `[data-testid="diff-grid"] td[data-k="new:${r}:${c}"]`,
  ) as HTMLElement;

describe('the merged file as a diff, before merging', () => {
  it('asks for nothing until opened; opened, asks with the decisions so far, against Main', async () => {
    const { calls } = fakeApi({ [PATH]: (call: FakeCall) => workbookAnswer(call.body as Ask) });
    render(<MergedFilePreview crId={CR} resolutions={{}} />);
    expect(asked(calls)).toEqual([]);
    open();
    await until(() => screen.queryByTestId('diff-grid') !== null);
    expect(asked(calls)).toEqual([{ resolutions: {}, against: 'main' }]);
    expect(cell(3, 2).textContent).toContain('45');
  });

  it('says what is not decided yet shows Main’s value for now', async () => {
    fakeApi({ [PATH]: (call: FakeCall) => workbookAnswer(call.body as Ask) });
    render(<MergedFilePreview crId={CR} resolutions={{}} />);
    open();
    await until(() => screen.queryByTestId('merged-preview-undecided') !== null);
    expect(screen.getByTestId('merged-preview-undecided').textContent).toContain(
      '1 conflict is not decided yet, so it shows Main’s value for now.',
    );
    // where it would write is outlined as not decided yet
    await until(() => screen.queryByTestId('diff-grid') !== null);
    expect(cell(2, 2).classList.contains('undecided')).toBe(true);
    expect(cell(2, 2).textContent).toContain('(not decided yet: Main’s for now)');
  });

  it('a decision made: asked again, and the cell it wrote is marked as your decision', async () => {
    const { calls } = fakeApi({ [PATH]: (call: FakeCall) => workbookAnswer(call.body as Ask) });
    const { rerender } = render(<MergedFilePreview crId={CR} resolutions={{}} />);
    open();
    await until(() => screen.queryByTestId('diff-grid') !== null);
    rerender(<MergedFilePreview crId={CR} resolutions={{ rent: 'branch' }} />);
    await until(() => cell(2, 2)?.classList.contains('decided') ?? false);
    expect(asked(calls).at(-1)).toEqual({ resolutions: { rent: 'branch' }, against: 'main' });
    expect(cell(2, 2).textContent).toContain('(your decision)');
    expect(cell(3, 2).classList.contains('decided')).toBe(false);
    expect(screen.queryByTestId('merged-preview-undecided')).toBeNull();
  });

  it('an answer worked out for other decisions than the page’s is not shown', async () => {
    fakeApi({
      // always the answer for no decisions, whatever is asked
      [PATH]: (call: FakeCall) => workbookAnswer({ ...(call.body as Ask), resolutions: {} }),
    });
    render(<MergedFilePreview crId={CR} resolutions={{ rent: 'branch' }} />);
    open();
    await until(() => screen.queryByTestId('merged-preview-reading') !== null);
    await until(() => false);
    expect(screen.queryByTestId('diff-grid')).toBeNull();
    expect(screen.getByTestId('merged-preview-reading')).toBeTruthy();
  });

  it('compared with the draft: asked again against the draft, and said so', async () => {
    const { calls } = fakeApi({ [PATH]: (call: FakeCall) => workbookAnswer(call.body as Ask) });
    render(<MergedFilePreview crId={CR} resolutions={{}} />);
    open();
    await until(() => screen.queryByTestId('diff-grid') !== null);
    fireEvent.click(screen.getByRole('button', { name: 'The draft' }));
    await until(() => asked(calls).at(-1)?.against === 'draft');
    expect(screen.getByRole('button', { name: 'The draft' }).getAttribute('aria-pressed')).toBe(
      'true',
    );
    await until(() => screen.queryByText(/What Main brings to this draft/) !== null);
  });

  it('every sheet is listed with its changes; another is asked for by its name', async () => {
    const { calls } = fakeApi({ [PATH]: (call: FakeCall) => workbookAnswer(call.body as Ask) });
    render(<MergedFilePreview crId={CR} resolutions={{}} />);
    open();
    await until(() => screen.queryByTestId('diff-grid') !== null);
    const tabs = screen.getByTestId('merged-preview-sheets');
    expect(
      within(tabs)
        .getAllByRole('button')
        .map((b) => b.textContent),
    ).toEqual(['Inputs (2 changes)', 'Costs (1 change)']);
    fireEvent.click(within(tabs).getByRole('button', { name: /Costs/ }));
    await until(() => asked(calls).at(-1)?.sheet === 'Costs');
    await until(() => cell(2, 1)?.textContent?.includes('2') ?? false);
    expect(within(tabs).getByRole('button', { name: /Costs/ }).getAttribute('aria-current')).toBe(
      'true',
    );
  });

  it('the cell details say tracing is not shown here, and trace nothing', async () => {
    fakeApi({ [PATH]: (call: FakeCall) => workbookAnswer(call.body as Ask) });
    render(<MergedFilePreview crId={CR} resolutions={{}} />);
    open();
    await until(() => screen.queryByTestId('diff-grid') !== null);
    expect(screen.getByTestId('merged-preview-no-trace').textContent).toContain(
      'not traced in this preview',
    );
    fireEvent.click(cell(3, 2));
    expect(screen.queryByTestId('cell-drivers')).toBeNull();
    expect(screen.queryByTestId('cell-feeds')).toBeNull();
    expect(screen.queryByTestId('cell-drivers-none')).toBeNull();
  });

  it('refused: the server’s words, in place of the diff', async () => {
    fakeApi({
      [PATH]: (call: FakeCall) => ({
        ...workbookAnswer(call.body as Ask),
        kind: 'refused',
        fileKind: 'xlsx',
        refusal: { kind: 'too_large', message: 'The merged file is too large to compare here.' },
      }),
    });
    render(<MergedFilePreview crId={CR} resolutions={{}} />);
    open();
    await until(() => screen.queryByTestId('merged-preview-refused') !== null);
    expect(screen.getByTestId('merged-preview-refused').textContent).toContain(
      'The merged file is too large to compare here.',
    );
  });

  it('failed: said, with Try again, which asks again', async () => {
    let fail = true;
    const { calls } = fakeApi({
      [PATH]: (call: FakeCall) =>
        fail ? failing(500, 'Something went wrong.')() : workbookAnswer(call.body as Ask),
    });
    render(<MergedFilePreview crId={CR} resolutions={{}} />);
    open();
    await until(() => screen.queryByRole('button', { name: /Try again/ }) !== null);
    fail = false;
    fireEvent.click(screen.getByRole('button', { name: /Try again/ }));
    await until(() => screen.queryByTestId('diff-grid') !== null);
    expect(asked(calls)).toHaveLength(2);
  });

  it('a document: the paragraph a decision wrote is marked as your decision', async () => {
    const before: DocModel = {
      blocks: [
        { index: 0, kind: 'p', text: 'The rent is 100.' },
        { index: 1, kind: 'p', text: 'Pay monthly.' },
      ],
    };
    const after: DocModel = {
      blocks: [
        { index: 0, kind: 'p', text: 'The rent is 120.' },
        { index: 1, kind: 'p', text: 'Pay monthly.' },
      ],
    };
    fakeApi({
      [PATH]: (call: FakeCall) => ({
        kind: 'docx',
        diff: diffDocs(before, after),
        before,
        after,
        mainVersionId: 30,
        draftVersionId: 31,
        against: 'main',
        decisions: decisionsToken((call.body as Ask).resolutions),
        unresolved: 0,
        sheets: [],
        sheet: null,
        decided: [{ conflictId: 'para|0', block: 0 }],
        undecided: [],
        unplaced: ['para|7'],
        unplacedCount: 1,
        outputs: null,
        notRecalculated: [],
      }),
    });
    render(<MergedFilePreview crId={CR} resolutions={{ 'para|0': 'branch' }} />);
    open();
    await until(() => document.querySelector('.blk.decided') !== null);
    const marked = document.querySelector('.blk.decided') as HTMLElement;
    expect(marked.textContent).toContain('120');
    expect(marked.textContent).toContain('(your decision)');
    // what could not be placed is said, so the outlines are never taken for all of them
    expect(screen.getByTestId('merged-preview-unplaced').textContent).toContain(
      '1 conflict in this document is not outlined',
    );
  });
});

describe('on the merge page', () => {
  const NOTE: MergeConflict = {
    id: 'item|Rent|note:B2',
    kind: 'item',
    sheet: 'Rent',
    location: 'note:B2',
    label: 'Note on B2',
    description: 'Both changed the note on B2.',
    base: { exists: true, text: 'Monthly' },
    main: { exists: true, text: 'Monthly, after tax' },
    branch: { exists: true, text: 'Monthly, before tax' },
    options: [
      { key: 'main', label: 'Keep Main’s' },
      { key: 'branch', label: 'Take the draft’s' },
    ],
    allowCustom: false,
  };
  const PARTS: PreviewParts = {
    mainVersionId: 50,
    draftVersionId: 60,
    mainMoved: true,
    checkingMergedFile: false,
    conflicts: [NOTE],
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
  };
  const MAY = ['read', 'comment', 'review', 'contribute', 'merge', 'manage', 'administer'];

  function openPage(access: object): FakeCall[] {
    const api = fakeApi({
      '/instance': INSTANCE,
      '/me': PRIYA,
      '/bootstrap': bootstrap,
      '/change-requests/5': { ...crFixture, access },
      '/change-requests/5/merge-preview': forDecisions(PARTS, {}),
      '/change-requests/5/merged-diff': (call: FakeCall) =>
        workbookAnswer({ ...(call.body as Ask), resolutions: (call.body as Ask).resolutions }),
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

  it('is offered under the conflicts, and asks with the decisions the merge would be made with', async () => {
    const calls = openPage({ role: 'owner', actions: MAY, refusals: {} });
    await until(() => screen.queryByTestId('merged-preview-open') !== null);
    fireEvent.click(screen.getByTestId('option-branch'));
    open();
    await until(() => calls.some((c) => c.path === '/change-requests/5/merged-diff'));
    const sent = calls.find((c) => c.path === '/change-requests/5/merged-diff')?.body as Ask;
    expect(sent.resolutions).toEqual({ [NOTE.id]: 'branch' });
  });

  it('is not offered to someone who may not merge: asking would be refused', async () => {
    const calls = openPage({
      role: 'reviewer',
      actions: ['read', 'comment', 'review'],
      refusals: { merge: 'Only owners and maintainers can merge.' },
    });
    await until(() => screen.queryByTestId('complete-merge') !== null);
    expect(screen.queryByTestId('merged-preview')).toBeNull();
    expect(calls.some((c) => c.path === '/change-requests/5/merged-diff')).toBe(false);
  });
});
