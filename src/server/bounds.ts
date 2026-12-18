/**
 * What grows with a file or with a merge's conflicts, cut to what one answer
 * carries (shared/api/bounds.ts): text clipped by code points, lists cut to
 * their first entries. Whatever the engine or a stored row holds, an answer
 * built through these stays under a fixed size.
 */
import type { ConflictVersion, MergeConflict } from '../engine';
import {
  COMBINED_MARKED,
  ENTRIES_SHOWN,
  EVENT_ENTRIES_SHOWN,
  LINES_SHOWN,
  TEXT_SHOWN,
} from '../shared/api/bounds';
import type { EventData } from '../shared/api/records';

/** A conflict as an answer shows it: `clipped` when any of its values or lines was cut. */
export type ShownConflict = MergeConflict & { clipped?: true };

/** `text` cut to TEXT_SHOWN characters, the last an ellipsis; as it is when short enough. */
export function clipText(text: string): string {
  return clipTextTo(text, TEXT_SHOWN);
}

/** `text` cut to `most` characters, as `clipText` cuts. */
export function clipTextTo(text: string, most: number): string {
  // at most `most` UTF-16 units are at most that many code points
  if (text.length <= most) return text;
  // 2n + 1 units hold more than n code points: past that, the text is longer than shown
  const points = Array.from(text.slice(0, most * 2 + 1));
  if (points.length <= most) return text;
  return `${points.slice(0, most - 1).join('')}…`;
}

/** Every string in `value` clipped, objects and arrays copied; `cut` is told when any was. */
export function clipDeep<T>(value: T, cut: () => void, most = TEXT_SHOWN): T {
  if (typeof value === 'string') {
    const clipped = clipTextTo(value, most);
    if (clipped !== value) cut();
    return clipped as T;
  }
  if (Array.isArray(value)) return value.map((item) => clipDeep(item, cut, most)) as T;
  if (value && typeof value === 'object')
    return Object.fromEntries(
      Object.entries(value).map(([key, item]) => [key, clipDeep(item, cut, most)]),
    ) as T;
  return value;
}

/** A conflict with every text clipped and each option's first LINES_SHOWN lines. */
export function shownConflict(conflict: MergeConflict): ShownConflict {
  let clipped = false;
  const cut = () => {
    clipped = true;
  };
  const side = (version: ConflictVersion | undefined) => version && clipDeep(version, cut);
  const shown: ShownConflict = {
    ...conflict,
    sheet: clipDeep(conflict.sheet, cut),
    location: clipDeep(conflict.location, cut),
    description: clipDeep(conflict.description, cut),
    ...(conflict.label === undefined ? {} : { label: clipDeep(conflict.label, cut) }),
    // a typed decision (`custom:<text>`) is as long as what was typed
    ...(conflict.resolution === undefined
      ? {}
      : { resolution: clipDeep(conflict.resolution, cut) }),
    ...(conflict.base ? { base: side(conflict.base) } : {}),
    ...(conflict.main ? { main: side(conflict.main) } : {}),
    ...(conflict.branch ? { branch: side(conflict.branch) } : {}),
    options: conflict.options.map(({ lines, ...option }) => {
      if (lines && lines.length > LINES_SHOWN) cut();
      return {
        ...clipDeep(option, cut),
        ...(lines ? { lines: clipDeep(lines.slice(0, LINES_SHOWN), cut) } : {}),
      };
    }),
  };
  return clipped ? { ...shown, clipped: true } : shown;
}

/** The first `most` of `list`, and how many it has. */
export function firstOf<T>(list: readonly T[], most: number): { shown: T[]; count: number } {
  return { shown: list.slice(0, most), count: list.length };
}

/** For text clipped where nothing records that it was. */
export const unmarked = (): void => undefined;

/**
 * An activity event's data as stored, bounded as answers show it: a refused
 * merge's residue and a writer's notices to their first EVENT_ENTRIES_SHOWN
 * (with how many), each clipped; the list of every decision that `cr.merged`
 * events once held, dropped (its count stays, in `conflictsResolved`).
 */
export function shownEventData(stored: string | null): EventData {
  const { resolutions: _listed, ...data } = (stored ? JSON.parse(stored) : {}) as EventData;
  for (const list of ['residue', 'notices'] as const) {
    const entries = data[list];
    if (!entries) continue;
    data[list] = clipDeep(entries.slice(0, EVENT_ENTRIES_SHOWN), unmarked);
    if (entries.length > EVENT_ENTRIES_SHOWN) data[`${list}Count`] = entries.length;
  }
  for (const text of ['wayThrough', 'note'] as const)
    if (typeof data[text] === 'string') data[text] = clipText(data[text]);
  return data;
}

/** A paragraph a document merge combined: where it is in the merged file, and its text. */
export interface CombinedParagraph {
  block: number;
  text: string;
}

/**
 * The paragraphs a merge combined, as a preview shows them: the first ENTRIES_SHOWN, each text
 * clipped (`clipped` on one cut), and `combinedCount` when there are more. Nothing when none.
 */
export function shownCombined(combined: readonly CombinedParagraph[] | undefined): {
  combined?: Array<CombinedParagraph & { clipped?: true }>;
  combinedCount?: number;
} {
  if (!combined?.length) return {};
  return {
    combined: combined.slice(0, ENTRIES_SHOWN).map(({ block, text }) => {
      const shown = clipText(text);
      return shown === text ? { block, text } : { block, text: shown, clipped: true as const };
    }),
    ...(combined.length > ENTRIES_SHOWN ? { combinedCount: combined.length } : {}),
  };
}

/**
 * Where the paragraphs a merge combined are, as a merged-file diff marks them: the first
 * `most` (COMBINED_MARKED), with `combinedCount` when there are more. Nothing when none.
 */
export function markedCombined(
  combined: readonly CombinedParagraph[] | undefined,
  most = COMBINED_MARKED,
): { combined?: number[]; combinedCount?: number } {
  if (!combined?.length) return {};
  return {
    combined: combined.slice(0, most).map((c) => c.block),
    ...(combined.length > most ? { combinedCount: combined.length } : {}),
  };
}
