// @vitest-environment jsdom
/**
 * A page that takes long to load says so after a few seconds, and why when the page knows (a
 * change request's merge is worked out as the page loads, which takes seconds for a large file),
 * rather than "Loading…" alone for as long as it takes.
 */
import { act, render, screen } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { beforeAll, beforeEach, describe, expect, it, vi } from 'vitest';
import { App } from '../../src/web/App';
import { Loading, LOADING_SLOW_MS } from '../../src/web/components/states';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi, notYet } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import { INSTANCE, PRIYA } from './instances';
import { passTime, until } from './page-clock';

// the two pages arrive lazily: loaded once here, they are there at once when the app asks, so
// no case waits on the machine for them
beforeAll(async () => {
  await import('../../src/web/pages/change-request/ChangeRequestPage');
  await import('../../src/web/pages/merge/MergePage');
});
// the page's clock moves only when a case moves it (the setup puts real timers back after each)
beforeEach(() => {
  vi.useFakeTimers();
});

describe('loading that takes long', () => {
  it('says it is still loading after a few seconds, and why when it is given', async () => {
    render(<Loading slowly="The merge is being worked out." />);
    expect(screen.getByRole('status').textContent).toBe(' Loading…');
    await act(() => vi.advanceTimersByTimeAsync(LOADING_SLOW_MS));
    expect(screen.getByRole('status').textContent).toContain('Still loading…');
    expect(screen.getByRole('status').textContent).toContain('The merge is being worked out.');
  });

  it.each([
    ['the change request page', '/cr/5'],
    ['the merge page', '/cr/5/merge'],
  ])('%s says why it takes long', async (_name, at) => {
    const { calls } = fakeApi({
      '/instance': INSTANCE,
      '/me': PRIYA,
      '/bootstrap': bootstrap,
      '/change-requests/5': () => new Promise(() => notYet),
      '/change-requests/5/merge-preview': () => new Promise(() => notYet),
    });
    render(
      <MemoryRouter initialEntries={[at]}>
        <ToastProvider>
          <App />
        </ToastProvider>
      </MemoryRouter>,
    );
    // the page itself has arrived once it asks for its request: its own wait starts then
    await until(() => calls.some((call) => call.path === '/change-requests/5'));
    await passTime(LOADING_SLOW_MS + 500);
    expect(document.body.textContent).toContain('Still loading…');
    expect(document.body.textContent).toMatch(/merge.*large file/);
  });
});
