/**
 * Kinds of change this app does not show in its own way yet (seam 6). The engine adds new kinds
 * as lists of items on a workbook or document diff; any list the app does not already read is
 * shown item by item with a generic row: what kind, which item, before and after.
 */

/** The least every item of a new kind carries, whatever else it holds. */
export interface OtherChange {
  /** where on the diff it came from (list name and position), which no other item shares */
  id: string;
  /** a camel-case name for the kind, e.g. "definedName" */
  kind: string;
  /** which item, e.g. "DiscountRate" or "Header (first page)" */
  label: string;
  /** as text; null when the item was added (before) or removed (after) */
  before: string | null;
  after: string | null;
}

/** The parts of each diff the app reads itself, which are never shown generically. */
export const KNOWN_DIFF_PARTS: Readonly<Record<'xlsx' | 'docx', readonly string[]>> = {
  xlsx: ['sheets', 'counts', 'summary', 'notices'],
  docx: ['blocks', 'counts', 'summary', 'notices'],
};

function isTextOrNone(value: unknown): value is string | null | undefined {
  return value === undefined || value === null || typeof value === 'string';
}

function asOtherChange(item: unknown, id: string): OtherChange | null {
  if (typeof item !== 'object' || item === null) return null;
  if (!('kind' in item) || !('label' in item)) return null;
  const { kind, label } = item;
  const before = 'before' in item ? item.before : undefined;
  const after = 'after' in item ? item.after : undefined;
  if (typeof kind !== 'string' || typeof label !== 'string') return null;
  if (!isTextOrNone(before) || !isTextOrNone(after)) return null;
  return { id, kind, label, before: before ?? null, after: after ?? null };
}

/** Items of kinds the app does not know, from every list on the diff it does not already read. */
export function otherChanges(diff: object, known: readonly string[]): OtherChange[] {
  const parts: [string, unknown][] = Object.entries(diff);
  return parts.flatMap(([part, value]) => {
    if (known.includes(part) || !Array.isArray(value)) return [];
    return value.flatMap((item: unknown, i) => asOtherChange(item, `${part}:${i}`) ?? []);
  });
}

/** "definedName" or "defined-name" → "Defined name". */
export function kindName(kind: string): string {
  const words = kind
    .replace(/([a-z0-9])([A-Z])/g, '$1 $2')
    .replace(/[-_]+/g, ' ')
    .trim()
    .toLowerCase();
  return words.charAt(0).toUpperCase() + words.slice(1);
}
