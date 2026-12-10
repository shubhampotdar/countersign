/**
 * What a link's token stands for (an invitation, a password reset), looked up when its page opens.
 * The token comes after "#" in the link, so it never reaches a server log. It is read once and
 * kept in memory, and the "#…" is taken off the address at once: it is not left in the address
 * bar or the history, where Back would bring a working form back. Another link opened in the same
 * tab starts a new lookup, and nothing found for the first token is shown meanwhile. Signing in on
 * the page draws it again for the signed-in app; the token held here carries over.
 */
import { useEffect, useState } from 'react';
import { useLocation, useNavigate } from 'react-router-dom';
import { type ApiError, request, toApiError } from '../../api/client';
import { tokenFrom } from '../../identity/next';

export type Lookup<T> =
  | { status: 'loading' }
  /** unknown, used, withdrawn or expired */
  | { status: 'gone' }
  | { status: 'failed'; error: ApiError }
  | { status: 'found'; found: T };

/** The token each kind of link brought, by its lookup path; in memory only, for this tab. */
const held = new Map<string, string>();

/** What one token turned out to stand for. */
interface Answer<T> {
  token: string;
  lookup: Lookup<T>;
}

export function useTokenLookup<T>(path: string): { token: string; lookup: Lookup<T> } {
  const { hash, pathname, search } = useLocation();
  const navigate = useNavigate();
  const fromLink = tokenFrom(hash);
  if (fromLink) held.set(path, fromLink);
  const [token, setToken] = useState(fromLink || (held.get(path) ?? ''));
  // a new link opened in this tab: its token replaces the one held
  if (fromLink && fromLink !== token) setToken(fromLink);
  const [answer, setAnswer] = useState<Answer<T> | null>(null);

  useEffect(() => {
    if (hash) navigate({ pathname, search }, { replace: true });
  }, [hash, pathname, search, navigate]);

  useEffect(() => {
    if (!token) return;
    const controller = new AbortController();
    request<T>(path, { method: 'POST', body: { token }, signal: controller.signal })
      .then((found) => setAnswer({ token, lookup: { status: 'found', found } }))
      .catch((e: unknown) => {
        const error = toApiError(e);
        if (error.reason === 'cancelled') return;
        setAnswer({
          token,
          lookup: error.status === 404 ? { status: 'gone' } : { status: 'failed', error },
        });
      });
    return () => controller.abort();
  }, [path, token]);

  // a link without a token (cut short in an email) stands for nothing
  if (!token) return { token, lookup: { status: 'gone' } };
  return { token, lookup: answer?.token === token ? answer.lookup : { status: 'loading' } };
}
