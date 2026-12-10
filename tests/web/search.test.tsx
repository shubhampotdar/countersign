// @vitest-environment jsdom
/**
 * Finding change requests across every workspace you are in: words in the title, a status, and
 * "mine" (opened by you, or asked of you), all kept in the address so a search can be shared.
 */
import { fireEvent, render, screen, waitFor } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import { App } from '../../src/web/App';
import { fakeApi, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import workspace from './fixtures/workspaces-1.json';
import { ADA, INSTANCE } from './instances';

const FOUND = { ...workspace.requests[0], workspace: { id: 1, name: 'Harbor Way' } };

function openAt(path: string): FakeCall[] {
  const page = { items: [FOUND], nextCursor: null };
  const api = fakeApi({
    '/instance': INSTANCE,
    '/me': ADA,
    '/bootstrap': bootstrap,
    '/me/notifications/unread-count': { unread: 0 },
    '/change-requests': page,
    '/change-requests?q=lease': page,
    '/change-requests?q=lease&status=merged': page,
    [`/change-requests?q=lease&status=merged&reviewer=${ADA.id}`]: page,
  });
  render(
    <MemoryRouter initialEntries={[path]}>
      <App />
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
});
