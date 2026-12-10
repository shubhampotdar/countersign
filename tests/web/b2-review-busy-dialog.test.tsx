// @vitest-environment jsdom
/**
 * Review probe P10: a dialog whose request never settles. Cancel, the close button, Escape and the
 * backdrop are all refused while busy, and the request has no time limit and cannot be aborted.
 */
import { act, fireEvent, render, screen, waitFor } from '@testing-library/react';
import { describe, expect, it, vi } from 'vitest';
import { ReviewModal } from '../../src/web/pages/change-request/ReviewModal';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi } from './fake-api';

describe('P10 a busy dialog whose request never settles', () => {
  it('can be left after ten minutes', async () => {
    const signals: (AbortSignal | null | undefined)[] = [];
    fakeApi({ '/change-requests/7/reviews': () => new Promise<object>(() => undefined) });
    const realFetch = globalThis.fetch;
    vi.stubGlobal('fetch', (input: RequestInfo | URL, init?: RequestInit) => {
      signals.push(init?.signal);
      return realFetch(input, init);
    });
    const onClose = vi.fn();
    // the clock is faked before the request starts, so its time limit is on the faked clock
    vi.useFakeTimers({ shouldAdvanceTime: true });
    render(
      <ToastProvider>
        <ReviewModal
          crId={7}
          versionId={41}
          initial="approved"
          onClose={onClose}
          onDone={vi.fn()}
        />
      </ToastProvider>,
    );
    fireEvent.click(screen.getByTestId('submit-review'));
    await waitFor(() =>
      expect(screen.getByRole('button', { name: 'Cancel' })).toHaveProperty('disabled', true),
    );
    await act(async () => {
      await vi.advanceTimersByTimeAsync(10 * 60 * 1000);
    });
    vi.useRealTimers();
    expect(screen.getByRole('alert').textContent).toContain('may or may not have gone through');
    const dialog = screen.getByRole('dialog');
    const escape = new Event('cancel', { cancelable: true });
    dialog.dispatchEvent(escape);
    // the dialog always takes Escape itself and hands it to its owner, which closes it
    const closedByEscape = onClose.mock.calls.length > 0;
    fireEvent.mouseDown(dialog);
    expect({
      requestHadAbortSignal: signals.some(Boolean),
      cancelDisabled: (screen.getByRole('button', { name: 'Cancel' }) as HTMLButtonElement)
        .disabled,
      closeDisabled: (screen.getByRole('button', { name: 'Close' }) as HTMLButtonElement).disabled,
      closedByEscape,
      closed: onClose.mock.calls.length > 0,
    }).toEqual({
      requestHadAbortSignal: true,
      cancelDisabled: false,
      closeDisabled: false,
      closedByEscape: true,
      closed: true,
    });
  });
});
