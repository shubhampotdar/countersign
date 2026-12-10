// @vitest-environment jsdom
/**
 * Mentions (`@[name](id)` in a comment's text): shown as "@name", as text and never as HTML, and
 * styled as a mention only for someone the page knows; written by typing "@" and a few letters,
 * which offers the members of the change request's workspace (GET /people?workspace=); and when
 * the server notified nobody for one, the person posting is told.
 */
import { fireEvent, render, screen, waitFor, type RenderResult } from '@testing-library/react';
import type { ReactElement } from 'react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { CommentThread } from '../../src/shared/api/change-requests';
import { NewComment, ReplyBox } from '../../src/web/components/Comments';
import { clockTime } from '../../src/web/format';
import { MentionScope } from '../../src/web/components/mentions/MentionScope';
import { MentionText, mentionsAsText } from '../../src/web/components/mentions/MentionText';
import { KnownPeople } from '../../src/web/people';
import { SessionProvider } from '../../src/web/session';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import { freshTab } from './storage-modes';

const PAVEL = {
  id: 'pavel',
  name: 'Pavel Novak',
  title: 'Counsel',
  team: 'Legal',
  initials: 'PN',
  color: '#5b4bb7',
};
const TEXT = 'Over to @[Pavel Novak](pavel) ';

function comment(mentions: string[]): Record<string, unknown> {
  return {
    id: 70,
    crId: 5,
    parentId: null,
    authorId: 'priya',
    body: TEXT,
    anchor: null,
    versionId: null,
    createdAt: '2026-12-10T09:00:00.000Z',
    mentions,
  };
}

const THREAD: CommentThread = {
  id: 40,
  crId: 5,
  authorId: 'pavel',
  body: 'Is the rent right?',
  createdAt: '2026-12-10T08:00:00.000Z',
  anchor: null,
  originalAnchor: null,
  outdated: false,
  resolved: false,
  resolvedBy: null,
  replies: [],
  repliesNextCursor: null,
};

function onPage(element: ReactElement): RenderResult {
  return render(
    <MemoryRouter>
      <ToastProvider>
        <SessionProvider userId="priya" account={null}>
          <KnownPeople users={{ pavel: PAVEL }}>
            <MentionScope workspaceId={1}>{element}</MentionScope>
          </KnownPeople>
        </SessionProvider>
      </ToastProvider>
    </MemoryRouter>,
  );
}

/** Types "@pa" into the comment box, picks Pavel, and posts. */
async function mentionPavel(): Promise<void> {
  const box = screen.getByTestId('new-comment') as HTMLTextAreaElement;
  fireEvent.change(box, { target: { value: 'Over to @pa', selectionStart: 11 } });
  await screen.findByRole('option', { name: /Pavel Novak/ });
  expect(box.getAttribute('aria-expanded')).toBe('true');
  fireEvent.keyDown(box, { key: 'Enter' });
  expect(box.value).toBe(TEXT);
  expect(screen.queryByRole('option')).toBeNull();
  fireEvent.click(screen.getByTestId('post-comment'));
}

describe('a mention in a comment', () => {
  it('reads as @name, and markup in the text stays text', () => {
    fakeApi({ '/bootstrap': bootstrap });
    onPage(<MentionText text={'Over to @[Pavel Novak](pavel): see <b>row 4</b>'} />);
    expect(screen.getByText('@Pavel Novak').className).toContain('mention');
    expect(document.body.textContent).toBe('Over to @Pavel Novak: see <b>row 4</b>');
    expect(document.querySelector('b')).toBeNull();
  });

  it('of someone the page does not know is plain text, not styled as a mention', () => {
    fakeApi({ '/bootstrap': bootstrap });
    onPage(<MentionText text="Ask @[Old Partner](gone) first" />);
    expect(screen.getByText(/@Old Partner/).className).not.toContain('mention');
  });
});

describe('a mention quoted as plain text', () => {
  it('reads as @name, as in the audit trail of the evidence', () => {
    expect(mentionsAsText('Ask @[Pavel Novak](pavel) and @[Ada](ada).')).toBe(
      'Ask @Pavel Novak and @Ada.',
    );
  });
});

describe('writing a mention', () => {
  it("offers the workspace's members, and puts the one picked in the text", async () => {
    const api = fakeApi({
      '/bootstrap': bootstrap,
      '/people?q=pa&workspace=1': { items: [PAVEL], nextCursor: null },
      '/change-requests/5/comments': comment(['pavel']),
    });
    onPage(<NewComment crId={5} anchor={null} onChanged={() => undefined} />);
    await mentionPavel();
    await waitFor(() =>
      expect(api.calls.find((c) => c.method === 'POST')?.body).toMatchObject({ body: TEXT }),
    );
    expect(await screen.findByText('Comment added')).toBeTruthy();
  });

  it('says who was not notified when the server notified nobody for a mention', async () => {
    fakeApi({
      '/bootstrap': bootstrap,
      '/people?q=pa&workspace=1': { items: [PAVEL], nextCursor: null },
      '/change-requests/5/comments': comment([]),
    });
    onPage(<NewComment crId={5} anchor={null} onChanged={() => undefined} />);
    await mentionPavel();
    expect((await screen.findByText(/not notified/)).textContent).toMatch(
      /Pavel Novak was not notified/,
    );
  });
});

describe('a comment refused for coming too fast (429)', () => {
  it('keeps the text, and says when to try again', async () => {
    const WORDS = 'Too many comments. Try again in 2 minutes.';
    fakeApi({
      '/bootstrap': bootstrap,
      '/change-requests/5/comments': () =>
        Response.json(
          { error: WORDS, code: 'rate_limited', requestId: 'req-1' },
          { status: 429, headers: { 'retry-after': '120' } },
        ),
    });
    onPage(<NewComment crId={5} anchor={null} onChanged={() => undefined} />);
    const box = screen.getByTestId('new-comment') as HTMLTextAreaElement;
    fireEvent.change(box, { target: { value: 'Rent looks high', selectionStart: 15 } });
    fireEvent.click(screen.getByTestId('post-comment'));
    expect(await screen.findByText(WORDS)).toBeTruthy();
    expect(box.value).toBe('Rent looks high');
    // the toast goes; what stays beside the box says when, and posting waits until then
    const again = `You can comment again at ${clockTime(new Date(Date.now() + 120_000))}.`;
    const button = screen.getByRole('button', { name: /Comment/, description: again });
    expect((button as HTMLButtonElement).disabled).toBe(true);
  });

  it('says the same under a reply box', async () => {
    fakeApi({
      '/bootstrap': bootstrap,
      '/change-requests/5/comments': () =>
        Response.json(
          { error: 'Too many comments. Try again in 1 minute.', code: 'rate_limited' },
          { status: 429, headers: { 'retry-after': '60' } },
        ),
    });
    onPage(<ReplyBox thread={THREAD} onChanged={() => undefined} />);
    const box = screen.getByRole('combobox', { name: 'Reply' }) as HTMLTextAreaElement;
    fireEvent.change(box, { target: { value: 'Agreed', selectionStart: 6 } });
    fireEvent.click(screen.getByRole('button', { name: /^Reply/ }));
    expect(await screen.findByText(/You can comment again at/)).toBeTruthy();
    expect(box.value).toBe('Agreed');
  });
});

describe('a comment refused for coming too fast, after the page loads again', () => {
  it('still has the typed text and says when to comment again', async () => {
    fakeApi({
      '/bootstrap': bootstrap,
      '/change-requests/5/comments': () =>
        Response.json(
          { error: 'Too many comments. Try again in 2 minutes.', code: 'rate_limited' },
          { status: 429, headers: { 'retry-after': '120' } },
        ),
    });
    const { unmount } = onPage(<NewComment crId={5} anchor={null} onChanged={() => undefined} />);
    fireEvent.change(screen.getByTestId('new-comment'), {
      target: { value: 'Rent looks high', selectionStart: 15 },
    });
    fireEvent.click(screen.getByTestId('post-comment'));
    await screen.findByText(/You can comment again at/);
    unmount();
    onPage(<NewComment crId={5} anchor={null} onChanged={() => undefined} />);
    expect((screen.getByTestId('new-comment') as HTMLTextAreaElement).value).toBe(
      'Rent looks high',
    );
    expect(screen.getByText(/You can comment again at/)).toBeTruthy();
    expect((screen.getByTestId('post-comment') as HTMLButtonElement).disabled).toBe(true);
    freshTab();
  });
});
