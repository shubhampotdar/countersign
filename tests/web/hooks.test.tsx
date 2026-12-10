// @vitest-environment jsdom
/** Loading what a page shows, and running what a button asks for. */
import { act, renderHook, waitFor } from '@testing-library/react';
import type { ReactNode } from 'react';
import { describe, expect, it, vi } from 'vitest';
import { request, WRITE_TIME_LIMIT_MS } from '../../src/web/api/client';
import { getDraft } from '../../src/shared/api/drafts';
import { getFile } from '../../src/shared/api/files';
import { useAction, useApi } from '../../src/web/api/hooks';
import { ToastProvider } from '../../src/web/toast';
import { failing, fakeApi, notYet } from './fake-api';

const wrapper = ({ children }: { children: ReactNode }): ReactNode => (
  <ToastProvider>{children}</ToastProvider>
);

describe('useApi', () => {
  it('never shows one address’s answer under another (review of B1)', async () => {
    let answerB: (value: unknown) => void = notYet;
    fakeApi({
      '/files/1': { name: 'one' },
      '/files/2': () => new Promise((resolve) => (answerB = resolve)).then((b) => Response.json(b)),
    });
    const { result, rerender } = renderHook(({ id }) => useApi(getFile, { params: { id } }), {
      initialProps: { id: 1 },
      wrapper,
    });
    await waitFor(() => expect(result.current.data).toEqual({ name: 'one' }));
    rerender({ id: 2 });
    expect(result.current.loading).toBe(true);
    expect(result.current.data).toBeNull();
    await act(async () => answerB({ name: 'two' }));
    await waitFor(() => expect(result.current.data).toEqual({ name: 'two' }));
  });

  it('is never loading and failed at once, and keeps the data while reloading', async () => {
    let calls = 0;
    fakeApi({
      '/files/1': () => {
        calls += 1;
        return calls === 1 ? failing(503, 'Busy.')() : { name: 'one' };
      },
    });
    const { result } = renderHook(() => useApi(getFile, { params: { id: 1 } }), { wrapper });
    await waitFor(() => expect(result.current.error?.message).toBe('Busy.'));
    act(() => result.current.reload());
    expect(result.current.loading).toBe(true);
    expect(result.current.error).toBeNull();
    await waitFor(() => expect(result.current.data).toEqual({ name: 'one' }));
  });
});

describe('useAction', () => {
  it('shows no toast for a session that ended: the sign-in dialog over the page says it', async () => {
    fakeApi({ '/drafts/1/close': failing(401, 'Your session has ended.') });
    const { result } = renderHook(() => useAction(), { wrapper });
    let succeeded = true;
    await act(async () => {
      succeeded = await result.current.run(async () => {
        await request('/drafts/1/close', { method: 'POST' });
      });
    });
    expect({ succeeded, toast: document.querySelector('.toast')?.textContent ?? null }).toEqual({
      succeeded: false,
      toast: null,
    });
  });

  it('says a change that ran out of time may have gone through, and loads the page again', async () => {
    let loads = 0;
    fakeApi({
      '/drafts/1': () => {
        loads += 1;
        return { id: 1 };
      },
      '/drafts/1/close': () => new Promise<object>(() => undefined),
    });
    vi.useFakeTimers({ shouldAdvanceTime: true });
    const { result } = renderHook(
      () => ({ page: useApi(getDraft, { params: { id: 1 } }), action: useAction() }),
      {
        wrapper,
      },
    );
    await waitFor(() => expect(result.current.page.data).not.toBeNull());
    let done: Promise<boolean> = Promise.resolve(true);
    act(() => {
      done = result.current.action.run(async () => {
        await request('/drafts/1/close', { method: 'POST' });
      });
    });
    await act(async () => {
      await vi.advanceTimersByTimeAsync(WRITE_TIME_LIMIT_MS);
    });
    vi.useRealTimers();
    expect(await done).toBe(false);
    await waitFor(() => expect(loads).toBe(2));
    expect(document.querySelector('.toast')?.textContent).toContain(
      'may or may not have gone through',
    );
  });
});
