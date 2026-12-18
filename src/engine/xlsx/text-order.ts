/**
 * Excel's order of values, as a sorted lookup searches and a comparison
 * ranks them: numbers, then text, then logical values; text whatever its
 * case ("apple" and "Apple" are equal) but not whatever its accents ("Jose"
 * and "José" are not). Comparisons (recalc.ts's config: accentSensitive),
 * sorted VLOOKUP, MATCH and XLOOKUP (excel-rounding.ts exactLookupsByCase),
 * text criteria such as "<c" (criteriaAsExcel) and the check that a searched
 * line is in order (unsure-inputs.ts inStrictOrder) all use it, so they agree.
 */

/** Text in Excel's order: case aside, accents counted. */
export const TEXT_ORDER = new Intl.Collator('en', { sensitivity: 'accent' });

/** Where a value stands among types: numbers 0, text 1, logical values 2; undefined for anything else. */
export function typeOrder(value: unknown): 0 | 1 | 2 | undefined {
  if (typeof value === 'number') return 0;
  if (typeof value === 'string') return 1;
  if (typeof value === 'boolean') return 2;
  return undefined;
}

/** Two values of the same type in Excel's order: negative, 0 or positive. */
export function sameTypeOrder(a: number | string | boolean, b: number | string | boolean): number {
  if (typeof a === 'string' && typeof b === 'string') return TEXT_ORDER.compare(a, b);
  const x = Number(a);
  const y = Number(b);
  return x < y ? -1 : x > y ? 1 : 0;
}
