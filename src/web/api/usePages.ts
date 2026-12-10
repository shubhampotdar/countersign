/**
 * A list endpoint read a page at a time (`?cursor=`): the first page loads like any page, and
 * `more` adds the next one under it. Loading the first page again (a new input, a reload, a
 * change that ran out of time) starts the list over, so pages from before never mix with new ones.
 */
import type { EndpointSpec, Page } from '../../shared/api';
import type { CallInput } from './call';
import type { ApiError } from './client';
import { useApi } from './hooks';
import { useRest, type ItemOf } from './useRest';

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

export function usePages<E extends EndpointSpec>(
  endpoint: E,
  input: CallInput<E> | null,
): Pages<ItemOf<E>> {
  const first = useApi(endpoint, input);
  // the endpoint is a list endpoint, so its response is a page of its items
  const rest = useRest(endpoint, input, first.data as Page<ItemOf<E>> | null);
  return { ...rest, error: first.error ?? rest.error, reload: first.reload };
}
