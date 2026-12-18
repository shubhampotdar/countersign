// @vitest-environment jsdom
/** A dialog's action: its failure is shown inside it, and it cannot be closed mid-flight. */
import { act, fireEvent, render, screen, waitFor } from '@testing-library/react';
import { describe, expect, it, vi } from 'vitest';
import { ReviewModal } from '../../src/web/pages/change-request/ReviewModal';
import { ToastProvider } from '../../src/web/toast';
import { unavailable } from './unavailable';
import { failing, fakeApi, notYet } from './fake-api';

const REVIEWS = '/change-requests/7/reviews';

function openReview(): { onClose: () => void; onDone: () => void } {
  const props = { onClose: vi.fn(), onDone: vi.fn() };
  render(
    <ToastProvider>
      <ReviewModal crId={7} versionId={41} initial="approved" {...props} />
    </ToastProvider>,
  );
  return props;
}

describe('a dialog’s action (review of B1)', () => {
  it('shows a failure inside the dialog, not as a toast under its backdrop', async () => {
    fakeApi({ [REVIEWS]: failing(409, 'This request was closed meanwhile.') });
    openReview();
    fireEvent.click(screen.getByTestId('submit-review'));
    const shown = await screen.findByText('This request was closed meanwhile.');
    expect(shown.closest('dialog')).not.toBeNull();
    expect(screen.getByTestId('request-id').textContent).toContain('req-test-1');
  });

  it('cannot be closed while its action is in flight', async () => {
    let answer: () => void = notYet;
    fakeApi({
      [REVIEWS]: () => new Promise<object>((done) => (answer = () => done({ ok: true }))),
    });
    const { onClose, onDone } = openReview();
    fireEvent.click(screen.getByTestId('submit-review'));
    await waitFor(() =>
      expect(unavailable(screen.getByRole('button', { name: 'Cancel' }))).toBe(true),
    );
    // what is let go below is the answer to a request that has come
    await waitFor(() => expect(answer).not.toBe(notYet));
    const dialog = screen.getByRole('dialog');
    const escape = new Event('cancel', { cancelable: true });
    dialog.dispatchEvent(escape);
    expect(escape.defaultPrevented).toBe(true);
    expect(onClose).not.toHaveBeenCalled();
    await act(async () => answer());
    await waitFor(() => expect(onDone).toHaveBeenCalled());
  });
});
