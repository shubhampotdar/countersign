// @vitest-environment jsdom
/** Loading what a page shows, and running what a button asks for. */
import { act, renderHook, waitFor } from '@testing-library/react';
import type { ReactNode } from 'react';
import { describe, expect, it, vi } from 'vitest';
import { request, WRITE_TIME_LIMIT_MS } from '../../src/web/api/client';
import { getWorkspace } from '../../src/shared/api/workspaces';
import { useAction, useApi } from '../../src/web/api/hooks';
import { IdentityProvider, useIdentity } from '../../src/web/identity/IdentityProvider';
import { ToastProvider } from '../../src/web/toast';
import { failing, fakeApi, notYet } from './fake-api';
import { WORKSPACE_1 } from './fixtures/typed';
import { ADA, INSTANCE } from './instances';

// two answers of one endpoint, told apart
const ONE = WORKSPACE_1;
const TWO = { ...WORKSPACE_1, activity: [] };

const wrapper = ({ children }: { children: ReactNode }): ReactNode => (
  <ToastProvider>{children}</ToastProvider>
);

describe('useApi', () => {
  it('never shows one address’s answer under another (review of B1)', async () => {
    let answerB: (value: unknown) => void = notYet;
    fakeApi({
      '/workspaces/1': ONE,
      '/workspaces/2': () =>
        new Promise((resolve) => (answerB = resolve)).then((b) => Response.json(b)),
    });
    const { result, rerender } = renderHook(({ id }) => useApi(getWorkspace, { params: { id } }), {
      initialProps: { id: 1 },
      wrapper,
    });
    await waitFor(() => expect(result.current.data).toEqual(ONE));
    rerender({ id: 2 });
    expect(result.current.loading).toBe(true);
    expect(result.current.data).toBeNull();
    await waitFor(() => expect(answerB).not.toBe(notYet));
    await act(async () => answerB(TWO));
    await waitFor(() => expect(result.current.data).toEqual(TWO));
  });

  it('is never loading and failed at once, and keeps the data while reloading', async () => {
    let calls = 0;
    fakeApi({
      '/workspaces/1': () => {
        calls += 1;
        return calls === 1 ? failing(503, 'Busy.')() : ONE;
      },
    });
    const { result } = renderHook(() => useApi(getWorkspace, { params: { id: 1 } }), { wrapper });
    await waitFor(() => expect(result.current.error?.message).toBe('Busy.'));
    act(() => result.current.reload());
    expect(result.current.loading).toBe(true);
    expect(result.current.error).toBeNull();
    await waitFor(() => expect(result.current.data).toEqual(ONE));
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
      '/workspaces/1': () => {
        loads += 1;
        return ONE;
      },
      '/drafts/1/close': () => new Promise<object>(() => undefined),
    });
    vi.useFakeTimers();
    const { result } = renderHook(
      () => ({ page: useApi(getWorkspace, { params: { id: 1 } }), action: useAction() }),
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

describe('a refusal of something the page offered (review of B3)', () => {
  it('reads the instance’s settings and who you are again, so the controls catch up', async () => {
    const api = fakeApi({
      '/instance': INSTANCE,
      '/me': ADA,
      '/drafts/1/close': failing(403, 'Only administrators can do this now.'),
    });
    const { result } = renderHook(() => ({ action: useAction(), identity: useIdentity() }), {
      wrapper: ({ children }: { children: ReactNode }): ReactNode => (
        <IdentityProvider>
          <ToastProvider>{children}</ToastProvider>
        </IdentityProvider>
      ),
    });
    await waitFor(() => expect(result.current.identity.state.status).toBe('signed-in'));
    await act(async () => {
      await result.current.action.run(async () => {
        await request('/drafts/1/close', { method: 'POST' });
      });
    });
    await waitFor(() => expect(api.calls.filter((c) => c.path === '/instance').length).toBe(2));
    expect(api.calls.filter((c) => c.path === '/me').length).toBe(2);
  });
});
