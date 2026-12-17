// @vitest-environment jsdom
/**
 * Finding change requests across every workspace you are in: words in the title, a status, and
 * "mine" (opened by you, or asked of you), all kept in the address so a search can be shared.
 */
import { act, fireEvent, render, screen, waitFor } from '@testing-library/react';
import { useEffect } from 'react';
import { MemoryRouter, useLocation, useNavigate } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import { App } from '../../src/web/App';
import { fakeApi, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import workspace from './fixtures/workspaces-1.json';
import { settle, until } from './page-clock';
import { ADA, INSTANCE } from './instances';

const FOUND = { ...workspace.requests[0], workspace: { id: 1, name: 'Harbor Way' } };

/** where the app is now, and a way to go somewhere else as a link or Back would */
const app = { address: '', goTo: (_path: string): void => undefined };
function Address(): null {
  const { search } = useLocation();
  const navigate = useNavigate();
  useEffect(() => {
    app.address = search;
    app.goTo = (path) => void navigate(path);
  }, [search, navigate]);
  return null;
}

/**
 * Keys as a browser sends them: each letter is added to what the box shows at that moment, with
 * no wait for the page to finish the last one (Testing Library's own typing waits for each).
 */
function typeWithNoPause(box: HTMLInputElement, text: string): void {
  const setValue = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')?.set;
  for (const letter of text) {
    setValue?.call(box, box.value + letter);
    box.dispatchEvent(new Event('input', { bubbles: true }));
  }
}

function openAt(path: string, answers: Record<string, unknown> = {}): FakeCall[] {
  const page = { items: [FOUND], nextCursor: null, users: workspace.users };
  const api = fakeApi({
    '/instance': INSTANCE,
    '/me': ADA,
    '/bootstrap': bootstrap,
    '/me/notifications/unread-count': { unread: 0 },
    '/change-requests': page,
    '/change-requests?q=lease': page,
    '/change-requests?q=lease&status=merged': page,
    [`/change-requests?q=lease&status=merged&reviewer=${ADA.id}`]: page,
    ...answers,
  });
  render(
    <MemoryRouter initialEntries={[path]}>
      <App />
      <Address />
    </MemoryRouter>,
  );
  return api.calls;
}

describe('finding change requests', () => {
  it('is reached from the top bar and lists what it finds with its workspace', async () => {
    openAt('/');
    fireEvent.click(await screen.findByRole('link', { name: 'Find change requests' }));
    const row = await screen.findByTestId('request-row');
    expect(row.textContent).toContain(FOUND.title);
    expect(row.textContent).toContain('Harbor Way');
  });

  it('asks the server for the words, status and person chosen', async () => {
    const calls = openAt('/search');
    await screen.findByTestId('request-row');
    fireEvent.change(screen.getByLabelText('Words in the title'), { target: { value: 'lease' } });
    fireEvent.change(screen.getByLabelText('Status'), { target: { value: 'merged' } });
    fireEvent.change(screen.getByLabelText('Whose'), { target: { value: 'reviewer' } });
    await waitFor(() =>
      expect(calls.map((c) => c.path)).toContain(
        `/change-requests?q=lease&status=merged&reviewer=${ADA.id}`,
      ),
    );
  });

  it('keeps every letter typed with no pause, and the address follows the box', async () => {
    openAt('/search');
    const box = (await screen.findByLabelText('Words in the title')) as HTMLInputElement;
    typeWithNoPause(box, 'rent');
    expect(box.value).toBe('rent');
    await waitFor(() => expect(new URLSearchParams(app.address).get('q')).toBe('rent'));
  });

  it('takes words from the address when it changes from elsewhere', async () => {
    openAt('/search?q=lease');
    const box = (await screen.findByLabelText('Words in the title')) as HTMLInputElement;
    expect(box.value).toBe('lease');
    act(() => app.goTo('/search'));
    await waitFor(() => expect(box.value).toBe(''));
  });

  it('shows the answer to the newest words, though an older answer comes after it', async () => {
    const OLDER = { ...FOUND, id: 99, title: 'Answer to the older words' };
    // the older words' answer is held until the newer words' answer is on the page
    const older: { answer?: () => void } = {};
    const calls = openAt('/search', {
      '/change-requests?q=le': () =>
        new Promise((resolve) => {
          older.answer = () => resolve({ items: [OLDER], nextCursor: null, users: {} });
        }),
    });
    const box = await screen.findByLabelText('Words in the title');
    fireEvent.change(box, { target: { value: 'le' } });
    fireEvent.change(box, { target: { value: 'lease' } });
    await waitFor(() => expect(app.address).toBe('?q=lease'));
    // both searches were sent; the list shows the later one's answer
    await until(
      () =>
        calls.some((c) => c.path === '/change-requests?q=le') &&
        (screen.queryAllByTestId('request-row')[0]?.textContent ?? '').includes(FOUND.title),
    );
    if (!older.answer) throw new Error('the older words were not asked about');
    older.answer();
    await settle();
    expect(calls.map((c) => c.path)).toContain('/change-requests?q=le');
    const rows = screen.getAllByTestId('request-row');
    expect(rows.map((row) => row.textContent).join()).not.toContain(OLDER.title);
    expect(rows[0].textContent).toContain(FOUND.title);
  });
});
