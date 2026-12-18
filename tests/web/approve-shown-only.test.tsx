// @vitest-environment jsdom
/**
 * Approve names the version whose comparison is on screen, and nothing else (eighteenth web look,
 * should 1): while the Changes tab is still comparing, the dialog's Approve is held with its reason
 * in words beside it, even when the dialog was opened as Request changes and switched to Approve,
 * and Enter in the dialog sends nothing. There is no falling back to the newest version. Request
 * changes needs no comparison, and names the newest version.
 */
import { fireEvent, render, screen, waitFor } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { keepFor } from '../../src/web/kept';
import { ReviewModal } from '../../src/web/pages/change-request/ReviewModal';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi, type FakeCall } from './fake-api';
import { freshTab } from './storage-modes';

// a note is kept for the person signed in, as the App would set it
beforeEach(() => {
  freshTab();
  keepFor('elena');
});

const REVIEWED = { ok: true };

function open(versionId: number | null, initial: 'approved' | 'changes_requested') {
  const api = fakeApi({ '/change-requests/5/reviews': REVIEWED });
  const view = (shown: number | null) => (
    <MemoryRouter>
      <ToastProvider>
        <ReviewModal
          crId={5}
          versionId={shown}
          newest={43}
          initial={initial}
          onClose={vi.fn()}
          onDone={vi.fn()}
        />
      </ToastProvider>
    </MemoryRouter>
  );
  const { rerender } = render(view(versionId));
  return { calls: api.calls, show: (shown: number) => rerender(view(shown)) };
}

const sent = (calls: FakeCall[]) =>
  calls.filter((c) => c.path === '/change-requests/5/reviews').map((c) => c.body);
const submit = () => screen.getByTestId('submit-review') as HTMLButtonElement;

describe('Approve in the review dialog', () => {
  it('is held, with why in words, while nothing is compared on screen; Enter sends nothing', async () => {
    const { calls } = open(null, 'changes_requested');
    fireEvent.click(screen.getByRole('radio', { name: /Approve/ }));
    expect(submit().disabled).toBe(true);
    const why = screen.getByTestId('approve-held');
    expect(why.textContent).toBe(
      'Approve once the changes are shown: the Changes tab is still comparing versions.',
    );
    expect(submit().getAttribute('aria-describedby')).toContain(why.id);
    fireEvent.submit(submit().closest('form') as HTMLFormElement);
    await new Promise((done) => setTimeout(done, 0));
    expect(sent(calls)).toEqual([]);
  });

  it('names the version on screen once its comparison is shown', async () => {
    const { calls, show } = open(null, 'approved');
    show(42);
    await waitFor(() => expect(submit().disabled).toBe(false));
    expect(screen.queryByTestId('approve-held')).toBeNull();
    fireEvent.click(submit());
    await waitFor(() => expect(sent(calls)).toHaveLength(1));
    expect(sent(calls)[0]).toMatchObject({ state: 'approved', versionId: 42 });
  });

  it('Request changes needs no comparison, and names the newest version', async () => {
    const { calls } = open(null, 'changes_requested');
    fireEvent.change(screen.getByTestId('review-body'), { target: { value: 'Fix B13.' } });
    expect(submit().disabled).toBe(false);
    fireEvent.click(submit());
    await waitFor(() => expect(sent(calls)).toHaveLength(1));
    expect(sent(calls)[0]).toMatchObject({ state: 'changes_requested', versionId: 43 });
  });
});
