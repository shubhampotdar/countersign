// @vitest-environment jsdom
/**
 * A page that takes long to load says so after a few seconds, and why when the page knows (a
 * change request's merge is worked out as the page loads, which takes seconds for a large file),
 * rather than "Loading…" alone for as long as it takes.
 */
import { act, render, screen } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { App } from '../../src/web/App';
import { Loading, LOADING_SLOW_MS } from '../../src/web/components/states';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi, notYet } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import { INSTANCE, PRIYA } from './instances';

const realSetTimeout = globalThis.setTimeout;
beforeEach(() => {
  vi.useFakeTimers({ shouldAdvanceTime: true });
});
afterEach(() => {
  vi.useRealTimers();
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
    fakeApi({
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
    // the page itself arrives (lazily, in real time) before its own wait starts
    await act(() => vi.advanceTimersByTimeAsync(1000));
    await act(
      () =>
        new Promise((resolve) => {
          realSetTimeout(resolve, 300);
        }),
    );
    await act(() => vi.advanceTimersByTimeAsync(LOADING_SLOW_MS + 500));
    expect(document.body.textContent).toContain('Still loading…');
    expect(document.body.textContent).toMatch(/merge.*large file/);
  });
});
