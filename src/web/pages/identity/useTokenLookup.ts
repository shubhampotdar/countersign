/**
 * What a link's token stands for (an invitation, a password reset), looked up once when its page
 * opens. The token comes after "#" in the link, so it never reaches a server log.
 */
import { useEffect, useState } from 'react';
import { useLocation } from 'react-router-dom';
import { type ApiError, request, toApiError } from '../../api/client';
import { tokenFrom } from '../../identity/next';

export type Lookup<T> =
  | { status: 'loading' }
  /** unknown, used, withdrawn or expired */
  | { status: 'gone' }
  | { status: 'failed'; error: ApiError }
  | { status: 'found'; found: T };

export function useTokenLookup<T>(path: string): { token: string; lookup: Lookup<T> } {
  const { hash } = useLocation();
  const token = tokenFrom(hash);
  // a link without a token (cut short in an email) stands for nothing
  const [lookup, setLookup] = useState<Lookup<T>>(
    token ? { status: 'loading' } : { status: 'gone' },
  );
  useEffect(() => {
    if (!token) return;
    const controller = new AbortController();
    request<T>(path, { method: 'POST', body: { token }, signal: controller.signal })
      .then((found) => setLookup({ status: 'found', found }))
      .catch((e: unknown) => {
        const error = toApiError(e);
        if (error.reason === 'cancelled') return;
        setLookup(error.status === 404 ? { status: 'gone' } : { status: 'failed', error });
      });
    return () => controller.abort();
  }, [path, token]);
  return { token, lookup };
}
