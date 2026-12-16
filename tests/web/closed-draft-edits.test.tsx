// @vitest-environment jsdom
/**
 * Edits kept for a draft that has since closed (merged, or discarded by someone) can never be
 * saved to it, and the editor used to say only "This draft is no longer active": the edits were
 * kept, unnamed and out of reach. Now the page says they are still kept, what they are, and offers
 * to copy them, download them as text, or discard them.
 */
import { fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import type { WorkbookModel } from '../../src/engine/browser';
import { App } from '../../src/web/App';
import { keepFor, KEPT, readKept, writeKept } from '../../src/web/kept';
import { editsAsText } from '../../src/web/pages/editor/closed-draft-edits';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import draft from './fixtures/drafts-5.json';
import { INSTANCE, PRIYA } from './instances';
import { freshTab } from './storage-modes';

const OWNER = {
  role: 'owner',
  actions: ['read', 'comment', 'review', 'contribute', 'merge', 'manage', 'administer'],
  refusals: {},
};
const DRAFT_ID = draft.draft.id;
const BOOK: WorkbookModel = {
  sheets: [{ name: 'Inputs', rowCount: 10, colCount: 4, cells: {} }],
};
const SHEET_EDITS = {
  kind: 'xlsx',
  openedOn: draft.head.id,
  savingOn: draft.head.id,
  message: '',
  edits: {
    typed: { Inputs: { '11:2': '999', '7:3': 'Checked with Sarah' } },
    rowEdits: [{ kind: 'insertRow', sheet: 'Inputs', row: 4 }],
  },
};

beforeEach(() => {
  freshTab();
  keepFor(PRIYA.id);
});

function openClosedDraft(page = `/d/${DRAFT_ID}/edit`): void {
  fakeApi({
    '/instance': INSTANCE,
    '/me': PRIYA,
    '/bootstrap': bootstrap,
    [`/drafts/${DRAFT_ID}`]: {
      ...draft,
      draft: { ...draft.draft, status: 'merged' },
      file: { ...draft.file, kind: 'xlsx' },
      access: OWNER,
    },
    [`/versions/${draft.head.id}/view`]: { kind: 'xlsx', version: draft.head, model: BOOK },
  });
  render(
    <MemoryRouter initialEntries={[page]}>
      <ToastProvider>
        <App />
      </ToastProvider>
    </MemoryRouter>,
  );
}

describe('edits kept for a draft that has closed', () => {
  it('the draft page says so too, where the person looks for the draft', async () => {
    writeKept(KEPT.editor(DRAFT_ID), JSON.stringify(SHEET_EDITS));
    openClosedDraft(`/d/${DRAFT_ID}`);
    await screen.findByTestId('draft-not-active');
    const note = await screen.findByTestId('kept-for-closed');
    expect(note.textContent).toContain('3 unsaved edits');
  });

  it('the draft page of a closed draft with nothing kept says nothing of edits', async () => {
    openClosedDraft(`/d/${DRAFT_ID}`);
    await screen.findByTestId('draft-not-active');
    expect(screen.queryByTestId('kept-for-closed')).toBeNull();
  });

  it('are said to be kept, and what they are', async () => {
    writeKept(KEPT.editor(DRAFT_ID), JSON.stringify(SHEET_EDITS));
    openClosedDraft();
    const note = await screen.findByTestId('kept-for-closed');
    expect(note.textContent).toContain('3 unsaved edits');
    expect(note.textContent).toContain('can no longer be saved to it');
  });

  it('can be copied as text', async () => {
    const writeText = vi.fn(() => Promise.resolve());
    Object.defineProperty(navigator, 'clipboard', { configurable: true, value: { writeText } });
    writeKept(KEPT.editor(DRAFT_ID), JSON.stringify(SHEET_EDITS));
    openClosedDraft();
    fireEvent.click(await screen.findByRole('button', { name: /Copy them/ }));
    await waitFor(() =>
      expect(writeText).toHaveBeenCalledWith(expect.stringContaining('Inputs!B11: 999')),
    );
    await screen.findByText(/Copied/);
  });

  it('can be discarded, after asking', async () => {
    writeKept(KEPT.editor(DRAFT_ID), JSON.stringify(SHEET_EDITS));
    openClosedDraft();
    fireEvent.click(await screen.findByRole('button', { name: /Discard them/ }));
    fireEvent.click(
      within(await screen.findByRole('dialog')).getByTestId('discard-kept-for-closed'),
    );
    await waitFor(() => expect(screen.queryByTestId('kept-for-closed')).toBeNull());
    expect(readKept(KEPT.editor(DRAFT_ID))).toBe('');
  });

  it('with none kept, the page says only that the draft is closed', async () => {
    openClosedDraft();
    await screen.findByText('This draft is no longer active.');
    expect(screen.queryByTestId('kept-for-closed')).toBeNull();
  });
});

describe('the edits as text', () => {
  it('a workbook’s: rows inserted or deleted, then each cell typed, by its address', () => {
    expect(editsAsText('xlsx', SHEET_EDITS.edits)).toEqual([
      'Inserted a row above row 4 on Inputs',
      'Inputs!B11: 999',
      'Inputs!C7: Checked with Sarah',
    ]);
  });

  it('a document’s: each paragraph’s new wording, by its number', () => {
    expect(editsAsText('docx', { blocks: [[3, 'The Tenant shall pay rent monthly.']] })).toEqual([
      'Paragraph 4: The Tenant shall pay rent monthly.',
    ]);
  });
});
