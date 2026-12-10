/**
 * Pages of a list (`page()` in the contract). The lists paged here are one
 * person's or one workspace's and short, so a page is a slice of the whole
 * list and the cursor is the position where the next page starts, encoded so
 * clients treat it as opaque.
 */
import type { Page, PageQuery } from '../../shared/api/common';
import { HttpError } from '../errors';

function decode(cursor: string): number {
  const text = Buffer.from(cursor, 'base64url').toString('utf8');
  if (!/^\d{1,9}$/.test(text))
    throw new HttpError('invalid_request', 'cursor is not one this server gave out.', {
      fields: [{ path: 'cursor', message: 'is not one this server gave out' }],
    });
  return Number(text);
}

export function pageOf<T>(items: readonly T[], query: PageQuery): Page<T> {
  const start = query.cursor === undefined ? 0 : decode(query.cursor);
  const end = start + query.limit;
  return {
    items: items.slice(start, end),
    nextCursor: end < items.length ? Buffer.from(String(end)).toString('base64url') : null,
  };
}

/** A page read from the database by position: `read` returns up to `limit` rows from `offset`. */
export function offsetPage<T>(
  query: PageQuery,
  read: (offset: number, limit: number) => T[],
): Page<T> {
  const start = query.cursor === undefined ? 0 : decode(query.cursor);
  // one more than asked, to know whether there is a next page
  const rows = read(start, query.limit + 1);
  const end = start + query.limit;
  return {
    items: rows.slice(0, query.limit),
    nextCursor: rows.length > query.limit ? Buffer.from(String(end)).toString('base64url') : null,
  };
}
