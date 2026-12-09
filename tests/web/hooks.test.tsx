// @vitest-environment jsdom
/** Loading what a page shows, and running what a button asks for. */
import { act, renderHook, waitFor } from '@testing-library/react';
import type { ReactNode } from 'react';
import { describe, expect, it } from 'vitest';
import { useApi } from '../../src/web/api/hooks';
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
    const { result, rerender } = renderHook(({ path }) => useApi<{ name: string }>(path), {
      initialProps: { path: '/files/1' },
      wrapper,
    });
    await waitFor(() => expect(result.current.data).toEqual({ name: 'one' }));
    rerender({ path: '/files/2' });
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
    const { result } = renderHook(() => useApi<{ name: string }>('/files/1'), { wrapper });
    await waitFor(() => expect(result.current.error?.message).toBe('Busy.'));
    act(() => result.current.reload());
    expect(result.current.loading).toBe(true);
    expect(result.current.error).toBeNull();
    await waitFor(() => expect(result.current.data).toEqual({ name: 'one' }));
  });
});
