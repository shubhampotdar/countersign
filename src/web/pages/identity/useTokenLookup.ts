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
import type { ResponseBody } from '../../../shared/api';
import { lookUpPasswordReset } from '../../../shared/api/identity';
import { lookUpInvitation } from '../../../shared/api/invitations';
import { call } from '../../api/call';
import { type ApiError, toApiError } from '../../api/client';
import { tokenFrom } from '../../identity/next';

export type Lookup<T> =
  | { status: 'loading' }
  /** unknown, used, withdrawn or expired */
  | { status: 'gone' }
  | { status: 'failed'; error: ApiError }
  | { status: 'found'; found: T };

/** The token each kind of link brought, by its lookup endpoint's path; in memory only, for this tab. */
const held = new Map<string, string>();

/** What one token turned out to stand for. */
interface Answer<T> {
  token: string;
  lookup: Lookup<T>;
}

/** The endpoints that look a link's token up: each takes `{ token }` and says what it stands for. */
type LookupEndpoint = typeof lookUpInvitation | typeof lookUpPasswordReset;

function lookUp(endpoint: LookupEndpoint, token: string, signal: AbortSignal) {
  const input = { body: { token }, signal };
  return endpoint === lookUpInvitation
    ? call(lookUpInvitation, input)
    : call(lookUpPasswordReset, input);
}

/**
 * Drop a link's token once it is used, so going Back and Forward to its page finds nothing to show
 * the form again with.
 */
export function forgetToken(endpoint: LookupEndpoint): void {
  held.delete(endpoint.path);
}

export function useTokenLookup<E extends LookupEndpoint>(
  endpoint: E,
): { token: string; lookup: Lookup<ResponseBody<E>> } {
  type T = ResponseBody<E>;
  const { path } = endpoint;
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
    lookUp(endpoint, token, controller.signal)
      // the answer of the endpoint asked, which is E
      .then((found) => setAnswer({ token, lookup: { status: 'found', found: found as T } }))
      .catch((e: unknown) => {
        const error = toApiError(e);
        if (error.reason === 'cancelled') return;
        setAnswer({
          token,
          lookup: error.status === 404 ? { status: 'gone' } : { status: 'failed', error },
        });
      });
    return () => controller.abort();
  }, [endpoint, token]);

  // a link without a token (cut short in an email) stands for nothing
  if (!token) return { token, lookup: { status: 'gone' } };
  return { token, lookup: answer?.token === token ? answer.lookup : { status: 'loading' } };
}
