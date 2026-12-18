/**
 * Why a column the person chose to match a sheet's rows by was not used
 * (`SheetDiff.rowMatching.keyNotUsed.why`, E5). One list, imported by the
 * server's evidence schema and the web, so a reason added here without a
 * sentence there fails their typecheck. It imports nothing.
 *
 * - repeats: a value stands twice, in either version
 * - empty: a record has nothing in the column
 * - missing: nothing in the column at all, in one of the versions
 * - unmatched: no value of it is in both versions, so it pairs no rows
 * - numbering: it numbers the rows (1, 2, 3, renumbered when a row comes or
 *   goes): where a row stands, not which record it is
 * - formulas: its cells are formulas, whose values follow the cells they
 *   read, not values typed for each record
 */
export const KEY_NOT_USED_REASONS = [
  'repeats',
  'empty',
  'missing',
  'unmatched',
  'numbering',
  'formulas',
] as const;

export type KeyNotUsedReason = (typeof KEY_NOT_USED_REASONS)[number];
