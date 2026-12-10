/**
 * Narrowing for values the engine's own bookkeeping guarantees: the alignment
 * of a matched sheet, the sheet a merge plan names, the old index of a deleted
 * paragraph. A missing value there is a bug in the engine, so it fails loudly
 * with the name of what was expected instead of carrying `undefined` along.
 */
export function must<T>(value: T | null | undefined, what: string): T {
  if (value === null || value === undefined) throw new Error(`Engine invariant broken: ${what}`);
  return value;
}

/**
 * The position a loop that advances by a search moves to, when it is past
 * `from`. A loop that did not move forward would run forever, which is a bug
 * in the engine: it fails loudly instead.
 */
export function forward(next: number, from: number, what: string): number {
  if (!(next > from)) throw new Error(`Engine invariant broken: ${what} did not move forward`);
  return next;
}
