/**
 * The rest of a list whose first part came with something else: a page's own data carries the
 * first items of a list that grows with use, and a cursor for the rest from the list's endpoint
 * (`…NextCursor`). `more` adds the next page under what is there. New first items (the page was
 * loaded again: a new array) start the rest over, so pages from before never mix with new ones.
 */
import { useState } from 'react';
import type { EndpointSpec, Page, ResponseBody } from '../../shared/api';
import type { UsersById } from '../../shared/api/records';
import { callWith, type CallInput } from './call';
import type { ApiError } from './client';
import { toApiError } from './client';

/** The item of a list endpoint's pages. */
export type ItemOf<E extends EndpointSpec> = ResponseBody<E> extends Page<infer T> ? T : never;

/** The first items of a list, and the cursor of the rest (null when there is no rest). */
export interface FirstItems<T> {
  items: readonly T[];
  nextCursor: string | null;
}

export interface Rest<T> {
  /** the first items and every page added after them; null until the first items are there */
  items: T[] | null;
  /** why the last "more" failed */
  error: ApiError | null;
  /** the next page, or null when there is none */
  more: (() => void) | null;
  loadingMore: boolean;
  /** the people the pages added after the first items name, for the names shown with them */
  users: UsersById;
}

/** The people a page names; a list whose pages name nobody has none. */
export function usersOf(page: unknown): UsersById {
  return (page as { users?: UsersById } | null)?.users ?? {};
}

/** What `more` added after one set of first items. */
interface Added<T> {
  /** the first items' array, the same object for as long as the data it came in is */
  after: readonly T[];
  items: T[];
  cursor: string | null;
  users: UsersById;
}

/** the same empty object each render, so what depends on it does not change */
const NOBODY: UsersById = {};

export function useRest<E extends EndpointSpec>(
  endpoint: E,
  input: CallInput<E> | null,
  first: FirstItems<ItemOf<E>> | null,
): Rest<ItemOf<E>> {
  type T = ItemOf<E>;
  const [added, setAdded] = useState<Added<T> | null>(null);
  const [loadingMore, setLoadingMore] = useState(false);
  const [error, setError] = useState<ApiError | null>(null);
  // what was added belongs to the first items it followed
  const extra = added && first && added.after === first.items ? added : null;
  const cursor = extra ? extra.cursor : (first?.nextCursor ?? null);

  const more = (): void => {
    if (!first || !input || !cursor || loadingMore) return;
    setLoadingMore(true);
    setError(null);
    // a list endpoint's query takes a cursor beside whatever filters it has
    const nextInput = {
      ...input,
      query: { ...(input.query as object | undefined), cursor },
    } as CallInput<E>;
    callWith(endpoint, nextInput)
      .then((page) => {
        // the endpoint is a list endpoint, so its response is a page of T
        const { items, nextCursor } = page as Page<T>;
        setAdded({
          after: first.items,
          items: [...(extra?.items ?? []), ...items],
          cursor: nextCursor,
          users: { ...extra?.users, ...usersOf(page) },
        });
      })
      .catch((e: unknown) => setError(toApiError(e)))
      .finally(() => setLoadingMore(false));
  };

  return {
    items: first ? [...first.items, ...(extra?.items ?? [])] : null,
    error,
    more: cursor ? more : null,
    loadingMore,
    users: extra?.users ?? NOBODY,
  };
}
