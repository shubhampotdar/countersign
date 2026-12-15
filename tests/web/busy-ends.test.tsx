// @vitest-environment jsdom
/**
 * When work ends, a busy button says how it ended: "Finished." after it went through, "That did
 * not go through." after a failure, and nothing when it is not told, rather than claim it went.
 * The hooks that run work say which it was.
 */
import { act, render, renderHook, screen } from '@testing-library/react';
import type { ReactNode } from 'react';
import { describe, expect, it } from 'vitest';
import { request } from '../../src/web/api/client';
import { useAction } from '../../src/web/api/hooks';
import { BusyButton } from '../../src/web/components/BusyButton';
import { ToastProvider } from '../../src/web/toast';
import { failing, fakeApi } from './fake-api';

const wrapper = ({ children }: { children: ReactNode }): ReactNode => (
  <ToastProvider>{children}</ToastProvider>
);

function endsWith(failed: boolean | undefined): string {
  const { rerender } = render(
    <BusyButton busy failed={failed}>
      Save
    </BusyButton>,
  );
  rerender(
    <BusyButton busy={false} failed={failed}>
      Save
    </BusyButton>,
  );
  return screen.getByRole('status').textContent ?? '';
}

describe('what a busy button says when the work ends', () => {
  it.each([
    [false, 'Finished.'],
    [true, 'That did not go through.'],
    [undefined, ''],
  ])('failed %s: “%s”', (failed, words) => {
    expect(endsWith(failed)).toBe(words);
  });
});

describe('useAction says whether the last run failed', () => {
  it('not before any run, yes after a refusal, no after one that went through', async () => {
    fakeApi({ '/drafts/1/close': failing(409, 'Closed already.'), '/drafts/2/close': {} });
    const { result } = renderHook(() => useAction(), { wrapper });
    expect(result.current.failed).toBe(false);
    await act(async () => {
      await result.current.run(async () => {
        await request('/drafts/1/close', { method: 'POST' });
      });
    });
    expect(result.current.failed).toBe(true);
    await act(async () => {
      await result.current.run(async () => {
        await request('/drafts/2/close', { method: 'POST' });
      });
    });
    expect(result.current.failed).toBe(false);
  });

  it('a refusal the page handles itself still did not go through', async () => {
    fakeApi({ '/drafts/1/close': failing(409, 'Closed already.') });
    const { result } = renderHook(() => useAction(), { wrapper });
    await act(async () => {
      await result.current.run(
        async () => {
          await request('/drafts/1/close', { method: 'POST' });
        },
        () => true,
      );
    });
    expect(result.current.failed).toBe(true);
  });
});
