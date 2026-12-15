// @vitest-environment jsdom
/**
 * Pages that save, when the save does not go as planned: a session that ends while editing, a
 * save that takes long, and one that fails. The person's edits stay on screen through all three,
 * and can be saved once the way is clear.
 */
import { fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import { App } from '../../src/web/App';
import { UploadCard } from '../../src/web/pages/draft/UploadCard';
import { SessionProvider } from '../../src/web/session';
import { ToastProvider } from '../../src/web/toast';
import { failing, fakeApi, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import draft from './fixtures/drafts-5.json';
import { unavailable } from './unavailable';
import { INSTANCE, PRIYA } from './instances';

const MAY_EDIT = {
  role: 'owner',
  actions: ['read', 'comment', 'review', 'contribute', 'merge', 'manage', 'administer'],
  refusals: {},
};
const VIEW = {
  kind: 'docx',
  version: draft.head,
  model: { blocks: [{ index: 0, kind: 'p', text: 'The rent is 100.' }] },
};
const SAVE = `/drafts/${draft.draft.id}/doc-edits`;

function openEditor(save: (call: FakeCall) => unknown): FakeCall[] {
  const api = fakeApi({
    '/instance': INSTANCE,
    '/me': PRIYA,
    '/bootstrap': bootstrap,
    [`/drafts/${draft.draft.id}`]: { ...draft, access: MAY_EDIT },
    [`/versions/${draft.head.id}/view`]: VIEW,
    [SAVE]: save,
    '/auth/sign-in': PRIYA,
  });
  render(
    <MemoryRouter initialEntries={[`/d/${draft.draft.id}/edit`]}>
      <App />
    </MemoryRouter>,
  );
  return api.calls;
}

async function edit(): Promise<void> {
  fireEvent.click(await screen.findByText('The rent is 100.'));
  fireEvent.change(screen.getByTestId('para-editor'), { target: { value: 'The rent is 120.' } });
}

/** An answer the test gives later, for a request the server takes long over. */
function heldBack(): { answer: () => Promise<unknown>; release: (value: unknown) => void } {
  const gate: { open?: (value: unknown) => void } = {};
  const held = new Promise<unknown>((done) => {
    gate.open = done;
  });
  return { answer: () => held, release: (value) => gate.open?.(value) };
}

const saved = (calls: FakeCall[]): FakeCall[] => calls.filter((c) => c.path === SAVE);

describe('saving from the editor', () => {
  it('keeps the edits when the session ends, and saves them after signing in again', async () => {
    let asked = 0;
    const calls = openEditor(() => {
      asked += 1;
      return asked === 1 ? failing(401, 'Your session has ended.')() : draft.head;
    });
    await edit();
    fireEvent.click(screen.getByTestId('save-doc-edits'));
    const dialog = await screen.findByRole('dialog');
    fireEvent.change(within(dialog).getByLabelText('Email'), {
      target: { value: 'priya@example.com' },
    });
    fireEvent.change(within(dialog).getByLabelText('Password'), {
      target: { value: 'the right password' },
    });
    fireEvent.click(within(dialog).getByRole('button', { name: 'Sign in' }));
    await waitFor(() => expect(screen.queryByRole('dialog')).toBeNull());
    // the editor and the edit in it are still there
    expect((screen.getByTestId('para-editor') as HTMLTextAreaElement).value).toBe(
      'The rent is 120.',
    );
    fireEvent.click(screen.getByTestId('save-doc-edits'));
    await waitFor(() => expect(saved(calls)).toHaveLength(2));
  });

  it('says it is saving while the server takes long, and cannot be sent twice', async () => {
    const { answer, release } = heldBack();
    const calls = openEditor(answer);
    await edit();
    const button = screen.getByTestId('save-doc-edits') as HTMLButtonElement;
    fireEvent.click(button);
    await waitFor(() => expect(unavailable(button)).toBe(true));
    fireEvent.click(button);
    expect(saved(calls)).toHaveLength(1);
    release(draft.head);
  });

  it('keeps the edits when saving fails, with the server’s words, to save again', async () => {
    let asked = 0;
    const calls = openEditor(() => {
      asked += 1;
      return asked === 1
        ? failing(429, 'Too many saves just now. Try again in a minute.')()
        : draft.head;
    });
    await edit();
    fireEvent.click(screen.getByTestId('save-doc-edits'));
    expect(await screen.findByText(/Too many saves just now/)).toBeTruthy();
    expect((screen.getByTestId('para-editor') as HTMLTextAreaElement).value).toBe(
      'The rent is 120.',
    );
    fireEvent.click(screen.getByTestId('save-doc-edits'));
    await waitFor(() => expect(saved(calls)).toHaveLength(2));
  });
});

/** The upload card, with a file chosen. */
function card(): void {
  render(
    <MemoryRouter>
      <ToastProvider>
        <SessionProvider userId="priya" account={null}>
          <UploadCard
            draftId={5}
            headVersionId={9}
            kind="docx"
            fileName="Model.docx"
            onDone={() => undefined}
          />
        </SessionProvider>
      </ToastProvider>
    </MemoryRouter>,
  );
  fireEvent.change(screen.getByTestId('upload-input'), {
    target: { files: [new File(['x'], 'Lease.docx')] },
  });
}

describe('uploading a version', () => {
  it('cannot be sent twice while the server takes long', async () => {
    const { answer, release } = heldBack();
    const api = fakeApi({ '/drafts/5/versions': answer });
    card();
    const button = screen.getByTestId('upload-submit') as HTMLButtonElement;
    fireEvent.click(button);
    await waitFor(() => expect(unavailable(button)).toBe(true));
    fireEvent.click(button);
    expect(api.calls.filter((c) => c.path === '/drafts/5/versions')).toHaveLength(1);
    release(draft.head);
  });

  it('keeps the chosen file when the upload fails, to send again', async () => {
    fakeApi({
      '/drafts/5/versions': failing(429, 'Too many uploads just now. Try again in a minute.'),
    });
    card();
    fireEvent.click(screen.getByTestId('upload-submit'));
    expect(await screen.findByText(/Too many uploads just now/)).toBeTruthy();
    expect(screen.getByText(/Lease\.docx/)).toBeTruthy();
    expect(unavailable(screen.getByTestId('upload-submit'))).toBe(false);
  });
});
