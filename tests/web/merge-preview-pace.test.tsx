// @vitest-environment jsdom
/**
 * Typing a final value asks for the merge preview once the typing pauses, not on every key: the
 * server works on a cancelled request to the end and allows each person a few tasks at a time, so
 * a preview per key would fill that allowance and refuse the merge itself (429).
 */
import { act, renderHook } from '@testing-library/react';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { PREVIEW_PAUSE_MS, useMergePreview } from '../../src/web/pages/merge/useMergePreview';
import { fakeApi, notYet } from './fake-api';

afterEach(() => vi.useRealTimers());

describe('the merge preview while someone types', () => {
  it('is asked for at once, then once per pause in the typing', async () => {
    vi.useFakeTimers({ shouldAdvanceTime: true });
    const api = fakeApi({ '/change-requests/4/merge-preview': () => new Promise(() => notYet) });
    const { rerender } = renderHook(({ text }) => useMergePreview('4', { c1: `custom:${text}` }), {
      initialProps: { text: '' },
    });
    for (const text of ['6', '6.', '6.1', '6.15']) rerender({ text });
    await act(async () => {
      await vi.advanceTimersByTimeAsync(PREVIEW_PAUSE_MS + 50);
    });
    const asked = api.calls.filter((c) => c.path.endsWith('/merge-preview'));
    expect(
      asked.map((c) => (c.body as { resolutions: Record<string, string> }).resolutions.c1),
    ).toEqual(['custom:', 'custom:6.15']);
  });
});
