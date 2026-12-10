/**
 * Keyset pages of a list: each page starts after the key of the last item of
 * the one before, so a page costs the same however deep it is, and an item
 * added meanwhile never shifts the rest. A cursor is opaque to clients.
 */
import { EMBEDDED_PAGE_SIZE, type Page } from '../../shared/api/common';
import { HttpError } from '../errors';

export { EMBEDDED_PAGE_SIZE };

/** Where a list in ascending order starts. */
export const FIRST_ASCENDING = 0;
/** Where a list in descending order starts. */
export const FIRST_DESCENDING = Number.MAX_SAFE_INTEGER;

const CURSOR = /^\d{1,15}$/;

/** The key a cursor stands for, or `start` without one. */
export function keyFrom(cursor: string | undefined, start: number): number {
  if (cursor === undefined) return start;
  if (!CURSOR.test(cursor))
    throw new HttpError('invalid_request', 'That page cursor is not one this server gave.', {
      fields: [{ path: 'cursor', message: 'is not a cursor this server gave' }],
    });
  return Number(cursor);
}

/**
 * A page from up to `limit + 1` rows in list order: the extra row, when there
 * is one, says there is a next page and is left out.
 */
export function pageOf<R>(
  rows: R[],
  limit: number,
  keyOfRow: (row: R) => number,
): { rows: R[]; nextCursor: string | null } {
  if (rows.length <= limit) return { rows, nextCursor: null };
  const kept = rows.slice(0, limit);
  return { rows: kept, nextCursor: String(keyOfRow(kept[limit - 1])) };
}

/** A page's items made from its rows. */
export async function mapPage<R, T>(
  page: { rows: R[]; nextCursor: string | null },
  view: (row: R, index: number) => T | Promise<T>,
): Promise<Page<T>> {
  const items: T[] = [];
  for (const [i, row] of page.rows.entries()) items.push(await view(row, i));
  return { items, nextCursor: page.nextCursor };
}
