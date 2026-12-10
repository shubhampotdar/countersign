/**
 * A list endpoint read a page at a time (`?cursor=`): the first page loads like any page, and
 * `more` adds the next one under it. Loading the first page again (a new input, a reload, a
 * change that ran out of time) starts the list over, so pages from before never mix with new ones.
 */
import { useState } from 'react';
import type { EndpointSpec, Page, ResponseBody } from '../../shared/api';
import { callWith, type CallInput } from './call';
import { useApi } from './hooks';
import type { ApiError } from './client';
import { toApiError } from './client';

/** The item of a list endpoint's pages. */
type ItemOf<E extends EndpointSpec> = ResponseBody<E> extends Page<infer T> ? T : never;

export interface Pages<T> {
  /** every page loaded so far, in order; null until the first one arrives */
  items: T[] | null;
  /** why the first page could not be loaded, or the last "more" failed */
  error: ApiError | null;
  /** the next page, or null on the last one; busy while it loads */
  more: (() => void) | null;
  loadingMore: boolean;
  reload: () => void;
}

/** What `more` added after one first page. */
interface Added<T> {
  first: Page<T>;
  items: T[];
  cursor: string | null;
}

export function usePages<E extends EndpointSpec>(
  endpoint: E,
  input: CallInput<E> | null,
): Pages<ItemOf<E>> {
  type T = ItemOf<E>;
  const first = useApi(endpoint, input);
  // the endpoint is a list endpoint, so its response is a page of T
  const firstPage = first.data as Page<T> | null;
  const [added, setAdded] = useState<Added<T> | null>(null);
  const [loadingMore, setLoadingMore] = useState(false);
  const [moreError, setMoreError] = useState<ApiError | null>(null);
  // what was added belongs to the first page it followed
  const extra = added && added.first === firstPage ? added : null;
  const cursor = extra ? extra.cursor : (firstPage?.nextCursor ?? null);

  const more = (): void => {
    if (!firstPage || !input || !cursor || loadingMore) return;
    setLoadingMore(true);
    setMoreError(null);
    // a list endpoint's query takes a cursor beside whatever filters it has
    const nextInput = {
      ...input,
      query: { ...(input.query as object | undefined), cursor },
    } as CallInput<E>;
    callWith(endpoint, nextInput)
      .then((page) => {
        const { items, nextCursor } = page as Page<T>;
        setAdded({
          first: firstPage,
          items: [...(extra?.items ?? []), ...items],
          cursor: nextCursor,
        });
      })
      .catch((e: unknown) => setMoreError(toApiError(e)))
      .finally(() => setLoadingMore(false));
  };

  return {
    items: firstPage ? [...firstPage.items, ...(extra?.items ?? [])] : null,
    error: first.error ?? moreError,
    more: cursor ? more : null,
    loadingMore,
    reload: first.reload,
  };
}
