/**
 * How much of what grows with a file, or with a merge's conflicts, one answer
 * carries. However long a cell's text or however many conflicts, no answer
 * outgrows these: a value is clipped (with `clipped` set on what holds it),
 * a list shows its first entries with how many there are, and the whole of
 * one conflict is fetched on its own (`GET /change-requests/:id/conflicts/:conflictId`).
 */

/** the characters of any one text value an answer shows (counted by code points, with "…" at a cut) */
export const TEXT_SHOWN = 2000;

/** the lines of any one option of a replace conflict an answer shows */
export const LINES_SHOWN = 10;

/** the conflicts a merge preview shows at a time, from `conflictsFrom` */
export const CONFLICTS_PAGE = 50;

/** the entries of any one list in an evidence pack; `cut` gives how many there are */
export const ENTRIES_SHOWN = 200;

/** the ids of decisions for conflicts no longer there a merge preview names (`gone`); `goneCount` gives how many */
export const GONE_SHOWN = 1000;

/** the ids of conflicts a merged-file diff does not mark (`unplaced`); `unplacedCount` gives how many */
export const UNPLACED_SHOWN = 1000;

/**
 * At most this many places of combined paragraphs a merged-file diff marks (MergedDiff.combined):
 * a number each, so about 60 KB at most, whatever the document
 */
export const COMBINED_MARKED = 10_000;

/** the problems a refused request names in `fields`; `fieldCount` gives how many there are */
export const FIELDS_SHOWN = 50;

/** the characters of a field's path a refusal shows (a key nobody declared may be any length) */
export const FIELD_PATH_SHOWN = 200;

/** the entries of any one list in an activity event (a refused merge's residue, a writer's notices) */
export const EVENT_ENTRIES_SHOWN = 20;

/** the rows one window of a sheet holds (`GET /versions/:id/sheet-window`) */
export const WINDOW_ROWS = 500;

/** the columns one window of a sheet holds */
export const WINDOW_COLS = 200;

/** the cells one window of a sheet spans, rows times columns */
export const WINDOW_CELLS = 20_000;
