// @vitest-environment jsdom
/**
 * Text is kept for the thing it was typed about. A cell's comment box stays on screen while the
 * person picks another cell, so it must show that cell's own text, never carry B1's words to B3;
 * and a review note survives the dialog closing for a newer version.
 */
import { fireEvent, render, screen, waitFor } from '@testing-library/react';
import type { ReactElement } from 'react';
import { MemoryRouter } from 'react-router-dom';
import { beforeEach, describe, expect, it } from 'vitest';
import type { CommentAnchor } from '../../src/shared/api/engine';
import { NewComment } from '../../src/web/components/Comments';
import { MentionScope } from '../../src/web/components/mentions/MentionScope';
import { ReviewModal } from '../../src/web/pages/change-request/ReviewModal';
import { keepFor } from '../../src/web/kept';
import { ToastProvider } from '../../src/web/toast';
import { failing, fakeApi } from './fake-api';
import { freshTab } from './storage-modes';

// what is typed is kept for the person signed in: Priya, as the App would set it
beforeEach(() => {
  freshTab();
  keepFor('priya');
});

/** B1 or B3 on the Rent sheet. */
const cellAt = (addr: 'B1' | 'B3'): CommentAnchor => ({
  sheet: 'Rent',
  r: Number(addr.slice(1)),
  c: 2,
  addr,
});

function Inspector({ addr }: { addr: 'B1' | 'B3' }): ReactElement {
  return (
    <MemoryRouter>
      <ToastProvider>
        <MentionScope workspaceId={1}>
          <NewComment crId={5} anchor={cellAt(addr)} onChanged={() => undefined} />
        </MentionScope>
      </ToastProvider>
    </MemoryRouter>
  );
}

const box = (): HTMLTextAreaElement => screen.getByTestId('new-comment') as HTMLTextAreaElement;

describe('a cell’s comment box', () => {
  it('shows each cell’s own text as the person moves between cells, and posts it on that cell', async () => {
    const api = fakeApi({ '/change-requests/5/comments': { id: 1, mentions: [] } });
    const { rerender } = render(<Inspector addr="B1" />);
    fireEvent.change(box(), { target: { value: 'B1 looks high' } });
    rerender(<Inspector addr="B3" />);
    expect(box().value).toBe('');
    fireEvent.change(box(), { target: { value: 'B3 is fine' } });
    rerender(<Inspector addr="B1" />);
    expect(box().value).toBe('B1 looks high');
    fireEvent.click(screen.getByTestId('post-comment'));
    await waitFor(() => expect(api.calls).toHaveLength(1));
    expect(api.calls[0].body).toMatchObject({
      body: 'B1 looks high',
      anchor: { addr: 'B1' },
    });
    rerender(<Inspector addr="B3" />);
    expect(box().value).toBe('B3 is fine');
  });
});

/** The review dialog, opened afresh for each key. */
const dialog = (key: number): ReactElement => (
  <MemoryRouter>
    <ToastProvider>
      <ReviewModal
        key={key}
        crId={5}
        versionId={41}
        initial="changes_requested"
        onClose={() => undefined}
        onDone={() => undefined}
      />
    </ToastProvider>
  </MemoryRouter>
);

describe('a review note', () => {
  it('is still there after a newer version closes the dialog and it is opened again', async () => {
    fakeApi({
      '/change-requests/5/reviews': failing(409, 'A newer version of the draft was saved.', {
        code: 'conflict',
        reason: 'head_moved',
      }),
    });
    const { unmount } = render(dialog(1));
    const note = screen.getByRole('textbox');
    fireEvent.change(note, { target: { value: 'Row 12 double counts rent.' } });
    fireEvent.click(screen.getByTestId('submit-review'));
    fireEvent.click(await screen.findByTestId('review-reload'));
    unmount();
    render(dialog(2));
    expect((screen.getByRole('textbox') as HTMLTextAreaElement).value).toBe(
      'Row 12 double counts rent.',
    );
  });
});
