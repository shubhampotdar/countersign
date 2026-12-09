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

/** "1 approval, 2 required" / "2 approvals, 1 required": reads naturally whatever the numbers. */
export function approvalCount(n: number, required: number): string {
  return `${plural(n, 'approval')}, ${required} required`;
}

export function fmtBytes(n: number): string {
  if (n < KB) return `${n} B`;
  if (n < MB) return `${(n / KB).toFixed(0)} KB`;
  return `${(n / MB).toFixed(1)} MB`;
}

/** "just now", "5 min ago", "yesterday", "3 days ago", then the date. */
export function relTime(iso: string): string {
  const date = new Date(iso);
  const seconds = (Date.now() - date.getTime()) / SECOND;
  if (seconds < JUST_NOW) return 'just now';
  if (seconds < HOUR) return `${Math.round(seconds / MINUTE)} min ago`;
  if (seconds < DAY) return `${Math.round(seconds / HOUR)} h ago`;
  if (seconds < 7 * DAY) {
    const days = Math.round(seconds / DAY);
    return days === 1 ? 'yesterday' : `${days} days ago`;
  }
  const thisYear = date.getFullYear() === new Date().getFullYear();
  return date.toLocaleDateString(undefined, {
    month: 'short',
    day: 'numeric',
    year: thisYear ? undefined : 'numeric',
  });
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
export function capitalize(s: string): string {
  return s.charAt(0).toUpperCase() + s.slice(1);
}

/** Where a conflict or decision is: "Assumptions!B13", "Rent Roll · Row 7", or a paragraph. */
export function conflictPlace(c: { sheet: string; location: string }): string {
  if (c.sheet === 'Document') return c.location;
  return /^[A-Z]+\d+$/.test(c.location) ? `${c.sheet}!${c.location}` : `${c.sheet} · ${c.location}`;
}

/** A merge decision that types the final value is sent as this prefix followed by the text. */
export const CUSTOM_CHOICE_PREFIX = 'custom:';
