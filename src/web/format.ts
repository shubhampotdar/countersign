/** Text formatting shared by every page: counts, sizes and times as people read them. */

const SECOND = 1000;
const MINUTE = 60;
const HOUR = 60 * MINUTE;
const DAY = 24 * HOUR;
/** Below this many seconds an event reads as "just now" rather than "1 min ago". */
const JUST_NOW = 45;
const KB = 1024;
const MB = 1024 * KB;

/** "3 versions", "1 version"; `many` for irregular plurals. */
export function plural(n: number, one: string, many = `${one}s`): string {
  return `${n} ${n === 1 ? one : many}`;
}

/**
 * What a page shows for a count about a comparison that the answer does not carry: the web works
 * none out, so a missing count is never shown as 0 or as a sum of the others.
 */
export const NOT_KNOWN = 'not known';

/** A comparison's count as a page shows it: the engine's number, or "not known". */
export function shownCount(n: number | undefined): string {
  return typeof n === 'number' ? n.toLocaleString('en-US') : NOT_KNOWN;
}

/** "1 approval, 2 required" / "2 approvals, 1 required": reads naturally whatever the numbers. */
export function approvalCount(n: number, required: number): string {
  return `${plural(n, 'approval')}, ${required} required`;
}

export function fmtBytes(n: number): string {
  if (n < KB) return `${n} B`;
  if (n < MB) return `${(n / KB).toFixed(0)} KB`;
  return `${(n / MB).toFixed(1)} MB`;
}

/** When something ends, in words: "in 5 min", "tomorrow", "in 6 days". */
function timeUntil(seconds: number): string | null {
  if (seconds < HOUR) return `in ${Math.round(seconds / MINUTE)} min`;
  if (seconds < DAY) return `in ${Math.round(seconds / HOUR)} h`;
  if (seconds < 7.5 * DAY) {
    const days = Math.round(seconds / DAY);
    return days === 1 ? 'tomorrow' : `in ${days} days`;
  }
  return null;
}

/** A day on the calendar: "Dec 17", with the year when it is not this year. */
function calendarDay(date: Date): string {
  const thisYear = date.getFullYear() === new Date().getFullYear();
  return date.toLocaleDateString(undefined, {
    month: 'short',
    day: 'numeric',
    year: thisYear ? undefined : 'numeric',
  });
}

/** When something happened ("5 min ago", "yesterday") or ends ("in 3 h", "tomorrow"). */
export function relTime(iso: string): string {
  const date = new Date(iso);
  const seconds = (Date.now() - date.getTime()) / SECOND;
  if (seconds < -JUST_NOW) return timeUntil(-seconds) ?? calendarDay(date);
  if (seconds < JUST_NOW) return 'just now';
  if (seconds < HOUR) return `${Math.round(seconds / MINUTE)} min ago`;
  if (seconds < DAY) return `${Math.round(seconds / HOUR)} h ago`;
  if (seconds < 7 * DAY) {
    const days = Math.round(seconds / DAY);
    return days === 1 ? 'yesterday' : `${days} days ago`;
  }
  return calendarDay(date);
}

export function absTime(iso: string): string {
  return new Date(iso).toLocaleString(undefined, {
    month: 'short',
    day: 'numeric',
    year: 'numeric',
    hour: 'numeric',
    minute: '2-digit',
  });
}

/** "Formulas changed" from "formulas changed". */
/** "14:32": a time later today, as the person's own clock shows it. */
export function clockTime(at: Date): string {
  return at.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
}

export function capitalize(s: string): string {
  return s.charAt(0).toUpperCase() + s.slice(1);
}

/**
 * Where a conflict or decision is: "Assumptions!B13", "Rent Roll · Row 7", or a paragraph. An
 * item (a note, a defined name, a rule) is located by an internal key such as "note:rent:1:2";
 * only its sheet is said here, and the item is named by its label beside it.
 */
export function conflictPlace(c: { sheet: string; location: string }): string {
  // a document's place, or a defined name that belongs to no sheet
  if (c.sheet === 'Document' || !c.sheet) return c.location;
  if (ITEM_KEY.test(c.location)) return c.sheet;
  return /^[A-Z]+\d+$/.test(c.location) ? `${c.sheet}!${c.location}` : `${c.sheet} · ${c.location}`;
}

const ITEM_KEY = /^[a-z][a-z-]*:/;

/** A merge decision that types the final value is sent as this prefix followed by the text. */
export const CUSTOM_CHOICE_PREFIX = 'custom:';
