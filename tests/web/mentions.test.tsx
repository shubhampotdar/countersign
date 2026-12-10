// @vitest-environment jsdom
/**
 * Mentions (`@[name](id)` in a comment's text): shown as "@name", as text and never as HTML;
 * written by typing "@" and a few letters, which offers people from GET /people?q=.
 */
import { fireEvent, render, screen, waitFor } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import { NewComment } from '../../src/web/components/Comments';
import { MentionText, mentionsAsText } from '../../src/web/components/mentions/MentionText';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi } from './fake-api';

const PAVEL = {
  id: 'pavel',
  name: 'Pavel Novak',
  title: 'Counsel',
  team: 'Legal',
  initials: 'PN',
  color: '#5b4bb7',
};

describe('a mention in a comment', () => {
  it('reads as @name, and markup in the text stays text', () => {
    render(<MentionText text={'Over to @[Pavel Novak](pavel): see <b>row 4</b>'} />);
    const mention = screen.getByText('@Pavel Novak');
    expect(mention.className).toContain('mention');
    expect(document.body.textContent).toBe('Over to @Pavel Novak: see <b>row 4</b>');
    expect(document.querySelector('b')).toBeNull();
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
  it('offers people as "@" and letters are typed, and puts the one picked in the text', async () => {
    const api = fakeApi({
      '/people?q=pa': { items: [PAVEL], nextCursor: null },
      '/change-requests/5/comments': {
        id: 70,
        crId: 5,
        parentId: null,
        authorId: 'priya',
        body: 'Over to @[Pavel Novak](pavel) ',
        anchor: null,
        versionId: null,
        createdAt: '2026-12-10T09:00:00.000Z',
        mentions: ['pavel'],
      },
    });
    render(
      <MemoryRouter>
        <ToastProvider>
          <NewComment crId={5} anchor={null} onPosted={() => undefined} />
        </ToastProvider>
      </MemoryRouter>,
    );
    const box = screen.getByTestId('new-comment') as HTMLTextAreaElement;
    fireEvent.change(box, { target: { value: 'Over to @pa', selectionStart: 11 } });
    const option = await screen.findByRole('option', { name: /Pavel Novak/ });
    expect(box.getAttribute('aria-expanded')).toBe('true');
    fireEvent.keyDown(box, { key: 'Enter' });
    expect(box.value).toBe('Over to @[Pavel Novak](pavel) ');
    expect(screen.queryByRole('option')).toBeNull();
    expect(option).toBeTruthy();
    fireEvent.click(screen.getByTestId('post-comment'));
    await waitFor(() =>
      expect(api.calls.find((c) => c.method === 'POST')?.body).toMatchObject({
        body: 'Over to @[Pavel Novak](pavel) ',
      }),
    );
  });
});
