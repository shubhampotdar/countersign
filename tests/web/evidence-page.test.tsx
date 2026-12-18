// @vitest-environment jsdom
/** The evidence pack page, rendered in the app shell against a fake server. */
import { cleanup, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import { App } from '../../src/web/App';
import { fakeApi } from './fake-api';
import { ACTING_AS_HEADER } from '../../src/shared/api/common';
import { DEMO_INSTANCE, INSTANCE, PRIYA } from './instances';
import bootstrap from './fixtures/bootstrap.json';
import evidence from './fixtures/change-requests-20-evidence.json';

function openEvidence(instance: typeof DEMO_INSTANCE, pack: unknown = evidence): void {
  fakeApi({
    '/instance': instance,
    '/me': PRIYA,
    '/bootstrap': bootstrap,
    '/change-requests/20/evidence': pack,
  });
  render(
    <MemoryRouter initialEntries={['/cr/20/evidence']}>
      <App />
    </MemoryRouter>,
  );
}

const withSetting = (combineWords: boolean): unknown => ({
  ...evidence,
  merge: { ...evidence.merge, combineWords },
});

describe('the evidence page', () => {
  it('opened by its address, asks for the pack only once the tab knows its person', async () => {
    // the pack names whoever asks for it, so the server refuses (428) a request that does not say
    const api = fakeApi({
      '/instance': INSTANCE,
      '/me': PRIYA,
      '/bootstrap': bootstrap,
      '/change-requests/20/evidence': evidence,
    });
    render(
      <MemoryRouter initialEntries={['/cr/20/evidence']}>
        <App />
      </MemoryRouter>,
    );
    const evidenceCalls = (): typeof api.calls =>
      api.calls.filter((call) => call.path.startsWith('/change-requests/20/evidence'));
    await waitFor(() => expect(evidenceCalls().length).toBeGreaterThan(0));
    const asked = evidenceCalls();
    expect(asked.map((call) => call.headers[ACTING_AS_HEADER.toLowerCase()])).toEqual(
      asked.map(() => PRIYA.id),
    );
  });

  it('links its breadcrumb to the workspace the change request is in', async () => {
    // request 20 is in the second workspace, Bayview
    fakeApi({
      '/instance': DEMO_INSTANCE,
      '/me': PRIYA,
      '/bootstrap': bootstrap,
      '/change-requests/20/evidence': evidence,
    });
    render(
      <MemoryRouter initialEntries={['/cr/20/evidence']}>
        <App />
      </MemoryRouter>,
    );
    const trail = within(await screen.findByRole('navigation', { name: 'Breadcrumb' }));
    const workspace = await trail.findByRole('link', { name: 'Bayview Medical Portfolio' });
    expect(workspace.getAttribute('href')).toBe('/w/2');
  });

  it('says it was signed by this installation, naming the key', async () => {
    openEvidence({
      ...DEMO_INSTANCE,
      evidenceKey: { keyId: evidence.signature.keyId, publicKey: evidence.signature.publicKey },
    });
    const signed = await screen.findByTestId('evidence-signature');
    expect(signed.textContent).toContain('Signed by this installation');
    expect(signed.textContent).toContain(evidence.signature.keyId.slice(0, 15));
    expect(signed.textContent).toContain('countersign verify-evidence');
  });

  it('warns when the key that signed it is not this installation’s', async () => {
    openEvidence({ ...DEMO_INSTANCE, evidenceKey: { keyId: 'sha256:other', publicKey: 'x' } });
    const signed = await screen.findByTestId('evidence-signature');
    expect(signed.textContent).toContain('not this installation’s key');
  });

  it('lists item changes, the notices and the cells not recalculated under what changed', async () => {
    const NOTICE = 'Charts are not compared.';
    openEvidence(DEMO_INSTANCE, {
      ...evidence,
      whatChanged: {
        ...evidence.whatChanged,
        items: [
          {
            kind: 'definedName',
            label: 'TaxRate',
            change: 'changed',
            before: '=Inputs!$B$4',
            after: '=Inputs!$B$5',
            sheet: null,
          },
        ],
        notices: [NOTICE],
        notRecalculated: ["'Rent Roll'!C4"],
      },
    });
    const items = await screen.findByTestId('evidence-items');
    expect(items.textContent).toContain('Defined name');
    expect(items.textContent).toContain('TaxRate');
    expect(items.textContent).not.toContain('definedName');
    expect(screen.getByTestId('evidence-notices').textContent).toContain(NOTICE);
    expect(screen.getByTestId('evidence-not-recalculated').textContent).toContain("'Rent Roll'!C4");
  });

  it('never says rows were matched by a chosen column from the columns saved with the file (sixteenth look)', async () => {
    // `rowKeys` is what the file had saved when the pack was made, not what the comparison did:
    // the engine does not match rows by a column yet, so saying so would be untrue
    openEvidence(DEMO_INSTANCE, {
      ...evidence,
      whatChanged: {
        ...evidence.whatChanged,
        rowKeys: [
          { sheet: 'Invoices', column: 1 },
          { sheet: 'Rent Roll', column: 3 },
        ],
      },
    });
    await screen.findByTestId('evidence-selfcheck');
    expect(screen.queryByTestId('evidence-row-keys')).toBeNull();
    expect(screen.getByTestId('evidence').textContent).not.toContain('matched by');
  });

  it('says how a document merge treated edits to different sentences of one paragraph (fifteenth look, should 5)', async () => {
    openEvidence(DEMO_INSTANCE, withSetting(true));
    expect((await screen.findByTestId('evidence-combine-words')).textContent).toBe(
      'Edits to different sentences of one paragraph were combined, as the workspace was set when merging.',
    );
    cleanup();
    openEvidence(DEMO_INSTANCE, withSetting(false));
    expect((await screen.findByTestId('evidence-combine-words')).textContent).toBe(
      'Edits to different sentences of one paragraph were asked about, not combined, as the workspace was set when merging.',
    );
    cleanup();
    // a workbook, or a merge recorded before the setting was kept: nothing is said
    openEvidence(DEMO_INSTANCE);
    await screen.findByTestId('evidence-selfcheck');
    expect(screen.queryByTestId('evidence-combine-words')).toBeNull();
  });

  it('says how each sheet’s rows were matched, as the comparison reported it (sixteenth look)', async () => {
    openEvidence(DEMO_INSTANCE, {
      ...evidence,
      whatChanged: {
        ...evidence.whatChanged,
        rowMatching: [
          { sheet: 'Rent roll', by: 'content', uncertainRows: 3 },
          { sheet: 'Assumptions', by: 'content', uncertainRows: 0 },
          { sheet: 'Ledger', by: 'position', uncertainRows: 0 },
        ],
      },
    });
    const said = await screen.findByTestId('evidence-row-matching');
    expect(said.textContent).toBe(
      'How rows were matched. The rows of Rent roll were matched by what they hold; 3 rows could be read either way. ' +
        'The rows of Assumptions were matched by what they hold. ' +
        'Some rows of Ledger were matched by their place on the sheet, not by what they hold: comparing them all would have taken too long.',
    );
  });

  it('names the column a sheet’s rows were matched by, only as the comparison reported it', async () => {
    openEvidence(DEMO_INSTANCE, {
      ...evidence,
      whatChanged: {
        ...evidence.whatChanged,
        rowMatching: [
          { sheet: 'Invoices', by: 'key', uncertainRows: 0 },
          { sheet: 'Ledger', by: 'key', uncertainRows: 0 },
        ],
        // Ledger's column is not named: what it was is not said
        rowsMatchedByKey: [{ sheet: 'Invoices', column: 3, header: 'Invoice No' }],
      },
    });
    expect((await screen.findByTestId('evidence-row-matching')).textContent).toBe(
      'How rows were matched. The rows of Invoices were matched by column C (Invoice No). ' +
        'The rows of Ledger were matched by the values in one column.',
    );
  });

  it('says whether the column was chosen or found by the comparison (nineteenth look, minor)', async () => {
    openEvidence(DEMO_INSTANCE, {
      ...evidence,
      whatChanged: {
        ...evidence.whatChanged,
        rowMatching: [
          { sheet: 'Invoices', by: 'key', uncertainRows: 0 },
          { sheet: 'Leases', by: 'key', uncertainRows: 0 },
        ],
        rowsMatchedByKey: [
          { sheet: 'Invoices', column: 3, header: 'Invoice No', named: true },
          { sheet: 'Leases', column: 1, header: 'Lease ID', named: false },
        ],
      },
    });
    expect((await screen.findByTestId('evidence-row-matching')).textContent).toBe(
      'How rows were matched. The rows of Invoices were matched by column C (Invoice No), as chosen for the sheet. ' +
        'The rows of Leases were matched by column A (Lease ID), which the comparison found: no value is in it twice.',
    );
  });

  it('says when a chosen column was not used, and why', async () => {
    openEvidence(DEMO_INSTANCE, {
      ...evidence,
      whatChanged: {
        ...evidence.whatChanged,
        rowMatching: [
          {
            sheet: 'Invoices',
            by: 'content',
            uncertainRows: 0,
            keyNotUsed: { column: 2, header: 'Amount', why: 'repeats' },
          },
        ],
      },
    });
    expect((await screen.findByTestId('evidence-row-matching')).textContent).toBe(
      'How rows were matched. The rows of Invoices were matched by what they hold. Column B (Amount) was chosen to match them, but a value is in it twice, so it was not used.',
    );
  });

  it('says nothing of how rows were matched for a document, or a pack made before it was recorded', async () => {
    openEvidence(DEMO_INSTANCE);
    await screen.findByTestId('evidence-selfcheck');
    expect(screen.queryByTestId('evidence-row-matching')).toBeNull();
  });

  it('says nothing of row keys where the rows were matched by what they hold', async () => {
    openEvidence(DEMO_INSTANCE);
    await screen.findByTestId('evidence');
    expect(screen.queryByTestId('evidence-row-keys')).toBeNull();
  });

  it('names rows, columns and sheets in the pages’ words, “added at the end” included', async () => {
    openEvidence(DEMO_INSTANCE, {
      ...evidence,
      whatChanged: {
        ...evidence.whatChanged,
        paragraphs: undefined,
        cells: [],
        structural: [
          { kind: 'col-inserted', sheet: 'Model', index: 4 },
          { kind: 'row-inserted', sheet: 'Model', index: 38, atEnd: true, label: 'Total' },
          { kind: 'sheet-renamed', sheet: 'Inputs', from: 'Assumptions' },
        ],
      },
    });
    const list = await screen.findByTestId('evidence-structural');
    const lines = [...list.querySelectorAll('li')].map((li) => li.textContent);
    expect(lines).toEqual([
      'Column inserted on “Model” at column D',
      'Row added at the end on “Model” at row 38: Total',
      'Sheet renamed: “Assumptions” is now “Inputs”',
    ]);
    expect(list.textContent).not.toMatch(/col inserted|row inserted on|-/);
  });

  it('draws no empty table under a count, and says when the count lists nothing here', async () => {
    openEvidence(DEMO_INSTANCE, {
      ...evidence,
      whatChanged: {
        ...evidence.whatChanged,
        changes: 3,
        paragraphs: [],
        cells: [],
        structural: [],
        items: [],
      },
    });
    const listed = await screen.findByTestId('evidence-none-listed');
    expect(listed.textContent).toContain('3 changes');
    expect(document.querySelectorAll('.ev-table tbody').length).toBe(
      [...document.querySelectorAll('.ev-table tbody')].filter((b) => b.children.length > 0).length,
    );
  });

  it('lists what is also different, and a table among the items', async () => {
    openEvidence(DEMO_INSTANCE, {
      ...evidence,
      whatChanged: {
        ...evidence.whatChanged,
        changes: 2,
        items: [
          {
            kind: 'table',
            label: 'Sales',
            change: 'added',
            before: null,
            after: 'named Sales; covers A1:C12 on Data',
            sheet: 'Data',
          },
        ],
        alsoDifferent: ['column widths on Sales'],
      },
    });
    expect((await screen.findByTestId('evidence-items')).textContent).toContain('Table');
    expect(screen.getByTestId('evidence-also-different').textContent).toContain(
      'column widths on Sales',
    );
  });

  it('names each conflict’s kind, and an item by its label rather than its key', async () => {
    const decidedBy = { id: 'priya', name: 'Priya Shah', title: 'Analyst' };
    openEvidence(DEMO_INSTANCE, {
      ...evidence,
      conflicts: [
        {
          kind: 'item',
          location: 'name::TaxRate',
          label: 'TaxRate',
          problem: 'Both sides changed the defined name TaxRate differently.',
          startingPoint: '0.21',
          main: '0.25',
          draft: '0.19',
          decision: 'main',
          decidedBy,
          decidedAt: evidence.generatedAt,
        },
      ],
    });
    const table = await screen.findByTestId('evidence-conflicts');
    expect(table.textContent).toContain('Both sides changed this differently');
    expect(table.textContent).not.toContain('name::TaxRate');
  });

  it('records a decision by the option’s own words, where the merge kept them (minor 11)', async () => {
    const decidedBy = { id: 'priya', name: 'Priya Shah', title: 'Analyst' };
    const moved = {
      id: 'paramove|6',
      kind: 'paragraph',
      location: 'Paragraph 7',
      label: null,
      problem: 'Both moved this paragraph.',
      startingPoint: 'The Buyer elects…',
      main: 'The Buyer elects…',
      draft: 'The Buyer elects…',
      decidedBy,
      decidedAt: evidence.generatedAt,
    };
    openEvidence(DEMO_INSTANCE, {
      ...evidence,
      conflicts: [
        { ...moved, decision: 'branch', decisionLabel: 'Where the draft moved it' },
        { ...moved, id: 'para|8', decision: 'branch' },
      ],
    });
    const table = await screen.findByTestId('evidence-conflicts');
    const decisions = within(table)
      .getAllByRole('cell')
      .filter((cell) => cell.getAttribute('data-label') === 'Decision')
      .map((cell) => cell.querySelector('b')?.textContent);
    // an older pack, with no label, keeps today's words
    expect(decisions).toEqual(['Where the draft moved it', 'used the draft']);
  });

  it('says which lists it cut and how long each is, and marks each value cut short', async () => {
    const decidedBy = { id: 'priya', name: 'Priya Shah', title: 'Analyst' };
    const decided = {
      id: 'cell|Inputs|B5',
      kind: 'cell',
      location: 'B5',
      label: null,
      problem: 'Both changed B5.',
      startingPoint: '1',
      main: `${'x'.repeat(1999)}…`,
      draft: '3',
      decision: 'main',
      decidedBy,
      decidedAt: evidence.generatedAt,
      clipped: true,
    };
    const whole = 'x'.repeat(2400);
    fakeApi({
      '/instance': DEMO_INSTANCE,
      '/me': PRIYA,
      '/bootstrap': bootstrap,
      '/change-requests/20/evidence': {
        ...evidence,
        conflicts: [decided],
        cut: { conflicts: 340, 'whatChanged.items': 1234 },
      },
      [`/change-requests/20/conflicts/${encodeURIComponent('cell|Inputs|B5')}`]: {
        state: 'merged',
        decision: { ...decided, main: whole, clipped: undefined },
      },
    });
    render(
      <MemoryRouter initialEntries={['/cr/20/evidence']}>
        <App />
      </MemoryRouter>,
    );
    const cut = await screen.findByTestId('evidence-cut');
    expect(cut.textContent).toContain('conflicts decided: the first 1 of 340');
    expect(cut.textContent).toContain(
      `items changed: the first ${evidence.whatChanged.items.length} of 1,234`,
    );
    expect(screen.getByTestId('evidence-cut-conflicts').textContent).toBe(
      'This record lists the first 1 of 340 conflicts decided.',
    );
    const table = screen.getByTestId('evidence-conflicts');
    expect(within(table).getByTestId('evidence-cut-short').textContent).toContain('cut short');
    // where the focus is the moment the whole value is on the page, before anything else runs: it
    // used to fall to the page until an effect after paint moved it (this test failed now and then)
    let focusWhenShown: Element | null = null;
    const watch = new MutationObserver(() => {
      if (focusWhenShown === null && table.textContent?.includes(whole)) {
        focusWhenShown = document.activeElement;
      }
    });
    watch.observe(table, { childList: true, subtree: true, characterData: true });
    fireEvent.click(within(table).getByTestId('evidence-show-whole'));
    await waitFor(() => expect(within(table).getByText(whole)).toBeTruthy());
    watch.disconnect();
    expect((focusWhenShown as Element | null)?.closest('tr')?.textContent).toContain(whole);
    expect(within(table).queryByTestId('evidence-cut-short')).toBeNull();
    // the button pressed is gone: the focus goes to the row shown whole, not to the page
    expect(document.activeElement?.closest('tr')?.textContent).toContain(whole);
  });

  it('a list it cut can be read to its end, a page at a time, and says how much is shown', async () => {
    const decidedBy = { id: 'priya', name: 'Priya Shah', title: 'Analyst' };
    const decided = (n: number): Record<string, unknown> => ({
      id: `cell|Inputs|B${n}`,
      kind: 'cell',
      location: `B${n}`,
      label: null,
      problem: `Both changed B${n}.`,
      startingPoint: '1',
      main: '2',
      draft: '3',
      decision: 'main',
      decidedBy,
      decidedAt: evidence.generatedAt,
    });
    const api = fakeApi({
      '/instance': DEMO_INSTANCE,
      '/me': PRIYA,
      '/bootstrap': bootstrap,
      '/change-requests/20/evidence': {
        ...evidence,
        conflicts: [decided(1)],
        cut: { conflicts: 3 },
      },
      '/change-requests/20/evidence/list?section=conflicts&from=1': {
        section: 'conflicts',
        from: 1,
        count: 3,
        entries: [decided(2), decided(3)],
        hashes: ['a'.repeat(64), 'b'.repeat(64)],
        clipped: [],
      },
    });
    render(
      <MemoryRouter initialEntries={['/cr/20/evidence']}>
        <App />
      </MemoryRouter>,
    );
    const table = await screen.findByTestId('evidence-conflicts');
    expect(within(table).getAllByRole('row')).toHaveLength(2);
    fireEvent.click(screen.getByTestId('evidence-more-conflicts'));
    await waitFor(() => expect(within(table).getAllByRole('row')).toHaveLength(4));
    expect(table.textContent).toContain('Both changed B3.');
    // all of it is shown now: nothing more to ask for, and the head says so
    expect(screen.queryByTestId('evidence-more-conflicts')).toBeNull();
    expect(screen.getByTestId('evidence-cut').textContent).toContain(
      'conflicts decided: all 3, shown here',
    );
    expect(api.calls.filter((c) => c.path.includes('/evidence/list'))).toHaveLength(1);
  });
});
