// @vitest-environment jsdom
/**
 * A sentence that says typed text is kept is taken from what the store actually did: kept across
 * a reload only when the browser's storage holds it. Each notice that makes the promise is shown
 * with storage working, full, and turned off, and what it says is what a reload then shows. When
 * text is held in this tab only, nothing loses it with a single unexplained button.
 */
import { act, fireEvent, render, screen, waitFor } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import type { Me } from '../../src/shared/api/identity';
import { USER_HEADER } from '../../src/shared/api/common';
import { App } from '../../src/web/App';
import { NOT_KEPT } from '../../src/web/components/NotKeptNote';
import { CANNOT_TELL, cannotTell } from '../../src/web/api/client';
import { keepFor } from '../../src/web/kept';
import { failing, fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import crPage from './fixtures/change-requests-5.json';
import { ADA, INSTANCE, PRIYA } from './instances';
import { freshTab, reloadTab, STORAGE_MODES, storageWorksAgain } from './storage-modes';

const PEOPLE: Record<string, Me> = { priya: PRIYA, ada: ADA };
const WORDS = 'Half a thought from Priya';
let signedIn: string | null = 'priya';
let sessionEnded = false;

/** The server, answering for whoever is signed in now. */
function serve(): void {
  fakeApi({
    '/instance': { ...INSTANCE, demo: false },
    '/me': () => (signedIn && !sessionEnded ? PEOPLE[signedIn] : failing(401, 'Sign in.')()),
    '/bootstrap': () => ({ ...bootstrap, users: [...bootstrap.users, PRIYA, ADA] }),
    '/me/notifications/unread-count': () =>
      sessionEnded ? failing(401, 'Your session has ended.')() : { unread: 0 },
    '/change-requests/5': crPage,
    '/auth/sign-out': { ok: true },
  });
  const fakeFetch = globalThis.fetch;
  vi.stubGlobal(
    'fetch',
    vi.fn(async (input: string, init?: RequestInit) => {
      const res = await fakeFetch(input, init);
      if (!signedIn) return res;
      const headers = new Headers(res.headers);
      headers.set(USER_HEADER, signedIn);
      return new Response(res.body, { status: res.status, headers });
    }),
  );
}

function open(): () => void {
  return render(
    <MemoryRouter initialEntries={['/cr/5']}>
      <App />
    </MemoryRouter>,
  ).unmount;
}

function showTab(): void {
  act(() => {
    document.dispatchEvent(new Event('visibilitychange'));
  });
}

async function typeComment(): Promise<void> {
  fireEvent.change(await screen.findByTestId('new-comment'), { target: { value: WORDS } });
}

const box = async (): Promise<string> =>
  ((await screen.findByTestId('new-comment')) as HTMLTextAreaElement).value;

beforeEach(() => {
  keepFor(null);
  signedIn = 'priya';
  sessionEnded = false;
});

describe.each(STORAGE_MODES)('with storage %s', (mode) => {
  const survives = mode === 'working';
  beforeEach(() => freshTab(mode));

  it('the notice for another person says what a reload would show', async () => {
    serve();
    const close = open();
    await typeComment();
    signedIn = 'ada';
    showTab();
    const notice = await screen.findByTestId('another-person');
    await waitFor(() => expect(notice.textContent).toContain('Ada Lovelace'));
    const said = notice.textContent ?? '';
    if (survives) {
      expect(said).toContain('kept for them');
      // and so it is: Priya, back after a reload, finds her words
      close();
      signedIn = 'priya';
      reloadTab();
      open();
      expect(await box()).toBe(WORDS);
    } else {
      expect(said).not.toContain('kept for them');
      expect(said).toContain('only in this tab');
      expect(said).toContain('sign in again as Priya Raman');
      // continuing is said to lose it, never a plain "Continue"
      expect(screen.getByTestId('another-person-reload').textContent).toContain('lose');
      // Priya signs in again elsewhere: the page carries on with her words, without a reload
      signedIn = 'priya';
      showTab();
      await waitFor(() => expect(screen.queryByTestId('another-person')).toBeNull());
      expect(await box()).toBe(WORDS);
    }
  });

  it('the session-ended dialog says leaving loses the text only when it would', async () => {
    serve();
    open();
    await typeComment();
    sessionEnded = true;
    showTab();
    const dialog = await screen.findByTestId('session-ended');
    expect(dialog.textContent?.includes('would lose what you typed')).toBe(!survives);
    if (survives) {
      // leaving for the sign-in page and back: the words are there
      fireEvent.click(screen.getByText('Go to sign-in page'));
      await screen.findByRole('heading', { name: 'Sign in' });
      sessionEnded = false;
      reloadTab();
      keepFor('priya');
      open();
      expect(await box()).toBe(WORDS);
    }
  });
});

it('“cannot tell” promises only what is on the page, which holds in every storage mode', () => {
  expect(CANNOT_TELL).not.toMatch(/is lost|kept/);
  expect(cannotTell('last save', 'Your edits are still here.')).not.toMatch(/is lost|kept/);
});

describe('the note that storage is not keeping text', () => {
  it('goes once storage works again, on the next thing typed', async () => {
    freshTab('full');
    serve();
    open();
    await typeComment();
    expect(await screen.findByText(NOT_KEPT)).toBeTruthy();
    storageWorksAgain();
    fireEvent.change(await screen.findByTestId('new-comment'), { target: { value: `${WORDS}.` } });
    await waitFor(() => expect(screen.queryByText(NOT_KEPT)).toBeNull());
  });

  it('goes when the tab is shown again with storage working, and what was typed is then kept', async () => {
    freshTab('full');
    serve();
    const close = open();
    await typeComment();
    expect(await screen.findByText(NOT_KEPT)).toBeTruthy();
    storageWorksAgain();
    showTab();
    await waitFor(() => expect(screen.queryByText(NOT_KEPT)).toBeNull());
    close();
    reloadTab();
    open();
    expect(await box()).toBe(WORDS);
  });
});
