// @vitest-environment jsdom
/**
 * A link's token is held in memory for the tab, so the page survives a reload of its address. Once
 * the link is used it is dropped: going Back and Forward to the page shows the link as spent, not
 * the form again (review of B3).
 */
import { renderHook, waitFor } from '@testing-library/react';
import type { ReactNode } from 'react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import { lookUpPasswordReset } from '../../src/shared/api/identity';
import { forgetToken, useTokenLookup } from '../../src/web/pages/identity/useTokenLookup';
import { fakeApi } from './fake-api';

const at =
  (path: string) =>
  ({ children }: { children: ReactNode }): ReactNode => (
    <MemoryRouter initialEntries={[path]}>{children}</MemoryRouter>
  );

describe('a reset link’s token', () => {
  it('is forgotten once used', async () => {
    const api = fakeApi({
      '/auth/password-reset/lookup': {
        email: 'ada@example.com',
        expiresAt: '2026-12-11T09:00:00.000Z',
      },
    });
    const first = renderHook(() => useTokenLookup(lookUpPasswordReset), {
      wrapper: at('/reset-password#tok-1'),
    });
    await waitFor(() => expect(first.result.current.lookup.status).toBe('found'));
    forgetToken(lookUpPasswordReset);
    first.unmount();

    const again = renderHook(() => useTokenLookup(lookUpPasswordReset), {
      wrapper: at('/reset-password'),
    });
    expect(again.result.current.lookup.status).toBe('gone');
    expect(api.calls.filter((c) => c.path === '/auth/password-reset/lookup')).toHaveLength(1);
  });
});
