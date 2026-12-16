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

/**
 * The first entries of `list`, each clipped, and how many there are in all: `total`, the
 * engine's count of everything not carried, when it gives one (its list may name only some),
 * else the list's own length.
 */
export function boundNotCarried(list: readonly string[], total?: number): NotCarried {
  return {
    notCarried: list.slice(0, NOT_CARRIED_SHOWN).map(clipped),
    notCarriedCount: Math.max(total ?? 0, list.length),
  };
}

/** What a self-check did not carry, bounded, with the engine's total (`notCarriedCount`). */
export function notCarriedOf(check: SelfCheckResult): NotCarried {
  return boundNotCarried(check.notCarried ?? [], check.notCarriedCount);
}

/** The column's value for what a merge's self-check did not carry. */
export function storeNotCarried(check: SelfCheckResult): string {
  return JSON.stringify(notCarriedOf(check));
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

/** A self-check as kept and sent: without the list and its total, which are kept once, apart. */
export function withoutNotCarried<T extends object>(
  check: T,
): Omit<T, 'notCarried' | 'notCarriedCount'> {
  const {
    notCarried: _kept,
    notCarriedCount: _counted,
    ...rest
  } = check as T & { notCarried?: unknown; notCarriedCount?: unknown };
  return rest;
}

/** A stored self-check read back, without the list (merges before review 9 kept it inside too). */
export function selfCheckOf(column: string | null): SelfCheckResult | null {
  const check = JSON.parse(column ?? 'null') as SelfCheckResult | null;
  return check && withoutNotCarried(check);
}
