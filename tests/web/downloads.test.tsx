// @vitest-environment jsdom
/**
 * A download is a request like any other: sent as the person the tab shows, and its answer
 * checked against that person before anything is saved. A tab left behind by a sign-in in another
 * tab saves no copy stamped for the new person: it gives way to the notice instead.
 */
import { fireEvent, render, screen, waitFor } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { Me } from '../../src/shared/api/identity';
import { ACTING_AS_HEADER, USER_HEADER } from '../../src/shared/api/common';
import { App } from '../../src/web/App';
import { keepFor } from '../../src/web/kept';
import { fakeApi, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import draftFixture from './fixtures/drafts-5.json';
import { ADA, INSTANCE, PRIYA } from './instances';
import { freshTab } from './storage-modes';

const PEOPLE: Record<string, Me> = { priya: PRIYA, ada: ADA };
const HEAD = draftFixture.head.id;
const NAME = 'Office Lease - Suite 410 (v3).docx';

let signedIn = 'priya';
/** The files the browser was handed to save. */
let saved: string[] = [];

beforeEach(() => {
  freshTab();
  keepFor(null);
  signedIn = 'priya';
  saved = [];
  vi.stubGlobal(
    'URL',
    Object.assign(URL, { createObjectURL: () => 'blob:copy', revokeObjectURL: () => undefined }),
  );
  vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(function (
    this: HTMLAnchorElement,
  ) {
    if (this.href.startsWith('blob:')) saved.push(this.download);
  });
});
afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
});

/** The server, answering for whoever is signed in now; the download as `download` says. */
function serve(download: () => Response): FakeCall[] {
  const api = fakeApi({
    '/instance': INSTANCE,
    '/me': () => PEOPLE[signedIn],
    '/bootstrap': () => ({ ...bootstrap, users: [...bootstrap.users, PRIYA, ADA] }),
    '/me/notifications/unread-count': { unread: 0 },
    '/drafts/5': draftFixture,
    [`/versions/${HEAD}/download`]: download,
  });
  const fakeFetch = globalThis.fetch;
  vi.stubGlobal(
    'fetch',
    vi.fn(async (input: string, init?: RequestInit) => {
      const res = await fakeFetch(input, init);
      const headers = new Headers(res.headers);
      headers.set(USER_HEADER, signedIn);
      return new Response(res.body, { status: res.status, headers });
    }),
  );
  return api.calls;
}

const theFile = (): Response =>
  new Response(new TextEncoder().encode('PK…'), {
    headers: {
      'content-type': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      'content-disposition': `attachment; filename*=UTF-8''${encodeURIComponent(NAME)}`,
    },
  });

async function downloadLatest(): Promise<void> {
  render(
    <MemoryRouter initialEntries={['/d/5']}>
      <App />
    </MemoryRouter>,
  );
  fireEvent.click(await screen.findByTestId('download-latest', undefined, { timeout: 5000 }));
}

describe('Download latest', () => {
  it('is sent as the tab’s person, and the copy is saved under the server’s name', async () => {
    const calls = serve(theFile);
    await downloadLatest();
    await waitFor(() => expect(saved).toEqual([NAME]));
    const sent = calls.find((c) => c.path === `/versions/${HEAD}/download`);
    expect(sent?.headers[ACTING_AS_HEADER.toLowerCase()]).toBe('priya');
  });

  it('from a tab left behind: the notice, and no copy saved', async () => {
    serve(() => {
      // another tab signed in as Ada just before
      signedIn = 'ada';
      return theFile();
    });
    await downloadLatest();
    const notice = await screen.findByTestId('another-person');
    await waitFor(() => expect(notice.textContent).toContain('Ada Lovelace'));
    expect(saved).toEqual([]);
  });

  it('refused: says why, and saves nothing', async () => {
    serve(() =>
      Response.json(
        { error: 'This version is no longer available.', code: 'not_found', requestId: 'r' },
        { status: 404 },
      ),
    );
    await downloadLatest();
    expect(await screen.findByText(/no longer available/)).toBeTruthy();
    expect(saved).toEqual([]);
  });
});
