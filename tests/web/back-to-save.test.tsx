// @vitest-environment jsdom
/**
 * In the document editor, Save is far from the paragraph being typed in (a page of paragraphs
 * away for a keyboard). One key goes back to it, and the page says which: Ctrl+S (⌘S on a Mac)
 * moves the focus to Save without saving, so nothing is sent by a key pressed out of habit.
 */
import { fireEvent, render, screen } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { expect, it } from 'vitest';
import { App } from '../../src/web/App';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import draft from './fixtures/drafts-5.json';
import { INSTANCE, PRIYA } from './instances';

const MAY_EDIT = {
  role: 'owner',
  actions: ['read', 'comment', 'review', 'contribute', 'merge', 'manage', 'administer'],
  refusals: {},
};

it('Ctrl+S in a paragraph goes to Save, sends nothing, and the page says so', async () => {
  const api = fakeApi({
    '/instance': INSTANCE,
    '/me': PRIYA,
    '/bootstrap': bootstrap,
    [`/drafts/${draft.draft.id}`]: {
      ...draft,
      file: { ...draft.file, kind: 'docx' },
      access: MAY_EDIT,
    },
    [`/versions/${draft.head.id}/view`]: {
      kind: 'docx',
      version: draft.head,
      model: { blocks: [{ index: 0, kind: 'p', text: 'The rent is 100.' }] },
    },
  });
  render(
    <MemoryRouter initialEntries={[`/d/${draft.draft.id}/edit`]}>
      <ToastProvider>
        <App />
      </ToastProvider>
    </MemoryRouter>,
  );
  fireEvent.click(await screen.findByText('The rent is 100.'));
  const box = await screen.findByTestId('para-editor');
  fireEvent.change(box, { target: { value: 'The rent is 120.' } });
  box.focus();
  const sends = api.calls.length;
  fireEvent.keyDown(box, { key: 's', ctrlKey: true });
  expect(document.activeElement).toBe(screen.getByTestId('save-doc-edits'));
  expect(api.calls.slice(sends).filter((c) => c.method !== 'GET')).toEqual([]);
  expect(screen.getByTestId('back-to-save').textContent).toMatch(/Ctrl\+S.*Save/);
});
