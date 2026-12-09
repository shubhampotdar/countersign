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
