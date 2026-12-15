/**
 * What a merge did not carry (the self-check's `notCarried`), bounded
 * wherever it is kept or sent, however long the engine's list: its first
 * NOT_CARRIED_SHOWN entries, each clipped to NOT_CARRIED_ENTRY_CHARS, and the
 * count of all. It is kept once, in its own column, never again inside the
 * self-check stored beside it.
 */
import type { SelfCheckResult } from '../engine';
import { NOT_CARRIED_ENTRY_CHARS, NOT_CARRIED_SHOWN } from '../shared/api/change-requests';

export interface NotCarried {
  notCarried: string[];
  notCarriedCount: number;
}

/** One entry, cut to the length an answer carries, by whole characters. */
function clipped(entry: string): string {
  if (entry.length <= NOT_CARRIED_ENTRY_CHARS) return entry;
  // cut by code points, so no character is split in two
  return `${Array.from(entry.slice(0, NOT_CARRIED_ENTRY_CHARS))
    .slice(0, NOT_CARRIED_ENTRY_CHARS - 1)
    .join('')}…`;
}

/** The first entries of `list`, each clipped, and how many it has. */
export function boundNotCarried(list: readonly string[]): NotCarried {
  return {
    notCarried: list.slice(0, NOT_CARRIED_SHOWN).map(clipped),
    notCarriedCount: list.length,
  };
}

/** The column's value for a merge's list. */
export function storeNotCarried(list: readonly string[]): string {
  return JSON.stringify(boundNotCarried(list));
}

/**
 * The column read back: bounded, with its count. A merge recorded before the
 * list was kept (null) gives undefined, as not known; one recorded before it
 * was bounded holds a plain list.
 */
export function storedNotCarried(column: string | null): NotCarried | undefined {
  if (column === null) return undefined;
  const kept: unknown = JSON.parse(column);
  if (Array.isArray(kept)) return boundNotCarried(kept as string[]);
  const { notCarried, notCarriedCount } = kept as NotCarried;
  return { ...boundNotCarried(notCarried), notCarriedCount };
}

/** A self-check as kept and sent: without the list, which is kept once, apart. */
export function withoutNotCarried<T extends object>(check: T): Omit<T, 'notCarried'> {
  const { notCarried: _kept, ...rest } = check as T & { notCarried?: unknown };
  return rest;
}

/** A stored self-check read back, without the list (merges before review 9 kept it inside too). */
export function selfCheckOf(column: string | null): SelfCheckResult | null {
  const check = JSON.parse(column ?? 'null') as SelfCheckResult | null;
  return check && withoutNotCarried(check);
}
