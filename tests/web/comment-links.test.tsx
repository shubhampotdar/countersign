// @vitest-environment jsdom
/**
 * A link to a comment (`/cr/5#comment-N`, as a notification gives) scrolls to it and puts focus on
 * it, loading earlier activity when it is not among the newest; and "Show earlier activity" puts
 * focus on the first item it loaded, not on the page.
 */
import { fireEvent, render, screen, waitFor } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import { App } from '../../src/web/App';
import { fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import cr5 from './fixtures/change-requests-5.json';
import { INSTANCE, PRIYA } from './instances';

const AT = '2026-11-18T19:00:00.000Z';
const EARLIER = '2026-11-17T19:00:00.000Z';

function thread(id: number, body: string, createdAt: string, replies: number[] = []) {
  return {
    id,
    crId: 5,
    authorId: 'elena',
    body,
    createdAt,
    anchor: null,
    originalAnchor: null,
    outdated: false,
    resolved: false,
    resolvedBy: null,
    replies: replies.map((r) => ({ id: r, authorId: 'david', body: `Reply ${r}`, createdAt })),
    repliesNextCursor: null,
  };
}

function commented(id: number, commentId: number, createdAt: string) {
  return {
    id,
    workspaceId: 1,
    fileId: 2,
    crId: 5,
    type: 'cr.comment',
    actorId: 'elena',
    data: { commentId },
    createdAt,
  };
}

/** The change request with one recent thread (70, its reply 71), and thread 80 a page earlier. */
const PAGE = {
  ...cr5,
  timeline: [...cr5.timeline, commented(90, 70, AT)],
  timelineNextCursor: 'e2',
  threads: [thread(70, 'Recent question', AT, [71])],
  threadsNextCursor: 't2',
};

function answer() {
  return fakeApi({
    '/instance': INSTANCE,
    '/me': PRIYA,
    '/bootstrap': bootstrap,
    '/me/notifications/unread-count': { unread: 0 },
    '/change-requests/5': PAGE,
    '/change-requests/5/timeline?cursor=e2': {
      items: [commented(80, 80, EARLIER)],
      nextCursor: null,
      users: {},
    },
    '/change-requests/5/threads?cursor=t2': {
      items: [thread(80, 'Old question', EARLIER)],
      nextCursor: null,
      users: {},
    },
  });
}

function show(path: string): void {
  answer();
  render(
    <MemoryRouter initialEntries={[path]}>
      <App />
    </MemoryRouter>,
  );
}

describe('a link to a comment', () => {
  it('puts focus on the reply it names', async () => {
    show('/cr/5#comment-71');
    await waitFor(() => expect(document.activeElement?.id).toBe('comment-71'));
    expect(document.activeElement?.textContent).toContain('Reply 71');
  });

  it('loads earlier activity until the comment is there', async () => {
    show('/cr/5#comment-80');
    await waitFor(() => expect(document.activeElement?.id).toBe('comment-80'));
    expect(document.activeElement?.textContent).toContain('Old question');
  });
});

describe('"Show earlier activity"', () => {
  it('puts focus on the first item it loaded', async () => {
    show('/cr/5');
    fireEvent.click(await screen.findByRole('button', { name: 'Show earlier activity' }));
    await waitFor(() => expect(document.activeElement?.closest('.tl-item')).not.toBeNull());
    const focused = document.activeElement?.textContent ?? '';
    expect(focused).toContain('Old question');
    expect(focused).not.toContain('Recent question');
  });
});
