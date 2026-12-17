// @vitest-environment jsdom
/**
 * A tab belongs to the person it was opened as. When another tab signs out and in as someone
 * else (or, in the demo, acts as someone else), this tab finds out from the next answer, or from
 * the one read it makes when it is shown again: a notice over the page (which stays as it was,
 * scrolled where it was, behind it) names whose page it was and who is signed in now, nothing more
 * is sent, and what was typed stays kept for the
 * person who typed it. Switching person in this tab, or the same person in two tabs, is no such
 * thing.
 */
import { act, fireEvent, render, screen, waitFor } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import type { Me } from '../../src/shared/api/identity';
import { USER_HEADER } from '../../src/shared/api/common';
import { App } from '../../src/web/App';
import { keepFor } from '../../src/web/kept';
import { fakeApi, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import crPage from './fixtures/change-requests-5.json';
import { ADA, INSTANCE, PRIYA } from './instances';
import { settle, until } from './page-clock';
import { freshTab, reloadTab } from './storage-modes';

const PEOPLE: Record<string, Me> = { priya: PRIYA, ada: ADA };

/** The browser's sign-in, shared by every tab: whoever signed in last, in any tab. */
let signedIn: string | null = 'priya';

beforeEach(() => {
  freshTab();
  keepFor(null);
  signedIn = 'priya';
});

/** The server, answering every request for whoever is signed in now (as USER_HEADER says). */
function serve(demo: boolean): FakeCall[] {
  const api = fakeApi({
    '/instance': { ...INSTANCE, demo },
    '/me': () =>
      signedIn ? PEOPLE[signedIn] : Response.json({ error: 'Sign in.' }, { status: 401 }),
    '/demo/sign-in': (call: FakeCall) => {
      signedIn = (call.body as { userId: string }).userId;
      return PEOPLE[signedIn];
    },
    '/bootstrap': () => ({ ...bootstrap, users: [...bootstrap.users, PRIYA, ADA] }),
    '/me/notifications/unread-count': { unread: 0 },
    '/change-requests/5': crPage,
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
  return api.calls;
}

function open(): () => void {
  return render(
    <MemoryRouter initialEntries={['/cr/5']}>
      <App />
    </MemoryRouter>,
  ).unmount;
}

/** The person comes back to this tab. */
function showTab(): void {
  act(() => {
    document.dispatchEvent(new Event('visibilitychange'));
  });
}

async function typeComment(text: string): Promise<void> {
  const box = await screen.findByTestId('new-comment');
  fireEvent.change(box, { target: { value: text } });
}

describe.each([
  ['signed out and in as someone else', false],
  ['in the demo, acted as someone else', true],
])('another tab %s', (_how, demo) => {
  it('gives way to a notice naming both, sends nothing more, and keeps what was typed', async () => {
    const calls = serve(demo);
    const close = open();
    await typeComment('Half a thought from Priya');
    const box = screen.getByTestId('new-comment');
    // in another tab: Ada now
    signedIn = 'ada';
    showTab();
    const notice = await screen.findByTestId('another-person');
    await waitFor(() => expect(notice.textContent).toContain('Ada Lovelace'));
    expect(notice.textContent).toContain('This page was Priya Raman’s.');
    // over the page, not in place of it: the same page, as it was, behind the notice
    expect(notice.closest('dialog')).not.toBeNull();
    expect(screen.getByTestId('new-comment')).toBe(box);
    expect((box as HTMLTextAreaElement).value).toBe('Half a thought from Priya');
    expect(screen.getByTestId('another-person-reload').textContent).toContain(
      'Continue as Ada Lovelace',
    );
    // the one read that found out, and the one that named Ada; shown again, only who is here now
    const made = calls.length;
    showTab();
    await until(() => calls.slice(made).some((c) => c.path === '/me'));
    await settle();
    expect(calls.slice(made).map((c) => c.path)).toEqual(['/me']);
    // the page loaded again, as Ada: Priya's words are not in her box
    close();
    reloadTab();
    const again = open();
    expect(((await screen.findByTestId('new-comment')) as HTMLTextAreaElement).value).toBe('');
    again();
    // and Priya, back on this browser, finds them
    signedIn = 'priya';
    reloadTab();
    open();
    expect(((await screen.findByTestId('new-comment')) as HTMLTextAreaElement).value).toBe(
      'Half a thought from Priya',
    );
  });
});

it('says nobody is signed in when the other tab signed out', async () => {
  serve(false);
  open();
  await typeComment('Half a thought');
  signedIn = null;
  // a 401 is the session ending, said as it always was; an answer naming nobody stops nothing
  showTab();
  expect((await screen.findAllByText(/session has ended|sign in again/i)).length).toBeGreaterThan(
    0,
  );
  expect(screen.queryByTestId('another-person')).toBeNull();
});

it('is nothing when the demo acts as someone else in this same tab', async () => {
  serve(true);
  open();
  fireEvent.click(await screen.findByTestId('user-switcher'));
  fireEvent.click(await screen.findByTestId('as-ada'));
  await waitFor(() => expect(screen.getByTestId('user-switcher').textContent).toContain('Ada'));
  showTab();
  await screen.findByTestId('new-comment');
  expect(screen.queryByTestId('another-person')).toBeNull();
});

it('is nothing for the same person in two tabs, each keeping its own words', async () => {
  const calls = serve(false);
  const close = open();
  await typeComment('Priya, in this tab');
  // the other tab is Priya's too: answers for her stop nothing
  const made = calls.length;
  showTab();
  await until(() => calls.slice(made).some((c) => c.path === '/me'));
  await settle();
  expect(screen.queryByTestId('another-person')).toBeNull();
  expect((screen.getByTestId('new-comment') as HTMLTextAreaElement).value).toBe(
    'Priya, in this tab',
  );
  close();
});
