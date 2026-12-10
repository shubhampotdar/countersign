/**
 * Everything the app keeps in the browser between pages: text typed and not yet sent, the
 * editor's unsaved edits, a returned copy the server holds, a save whose answer is awaited, a pause the server asked for. All of it
 * belongs to a person. Each key carries the person's id, so on a shared browser nobody sees what
 * someone else typed; signing out forgets that person's things; a session that ended (not a
 * sign-out) keeps them, for that same person only, when they sign in again.
 *
 * Kept in this tab's session storage, which goes when the tab closes; in a page's memory when the
 * browser has storage turned off.
 */

/** Every kind of thing kept, and how its key is made: the one list of what the app keeps. */
export const KEPT = {
  /** a new comment on a change request, or on one place in it */
  comment: (crId: number, anchor: unknown): string => `comment:${crId}:${JSON.stringify(anchor)}`,
  /** a reply in a comment thread */
  reply: (threadId: number): string => `reply:${threadId}`,
  /** the note of a review being written */
  review: (crId: number): string => `review:${crId}`,
  /** a request for review being written: its title and description */
  askReviewTitle: (draftId: number): string => `ask-review:${draftId}:title`,
  askReviewDescription: (draftId: number): string => `ask-review:${draftId}:description`,
  /** the editor's unsaved edits for a draft */
  editor: (draftId: number): string => `editor:${draftId}`,
  /** a save of the editor's edits whose answer is awaited */
  attempt: (draftId: number): string => `attempt:${draftId}`,
  /** a returned copy read and held by the server, with what was typed about it */
  placedCopy: (fileId: number): string => `placed-copy:${fileId}`,
  /** until when the server asked this person to wait before commenting or reviewing again */
  pause: (what: 'comment' | 'review'): string => `${what}-pause-until`,
} as const;

export type KeptKind = keyof typeof KEPT;

const PREFIX = 'kept:';

/** Where things are kept when the browser has session storage turned off: this page only. */
const fallback = new Map<string, string>();

/** The person things are kept for now; nobody before anyone is known. */
let owner: string | null = null;

/** Called as a person's pages start: what is read and written from now on is theirs. */
export function keepFor(person: string | null): void {
  owner = person;
}

const stored = (person: string, key: string): string => `${PREFIX}${person}:${key}`;

/** What is kept under `key` for the person using the app now; '' when nothing (or nobody). */
export function readKept(key: string): string {
  if (owner === null) return '';
  const at = stored(owner, key);
  try {
    return sessionStorage.getItem(at) ?? '';
  } catch {
    return fallback.get(at) ?? '';
  }
}

/** Keeps `text` under `key` for the person using the app now; '' forgets it. */
export function writeKept(key: string, text: string): void {
  if (owner === null) return;
  const at = stored(owner, key);
  try {
    if (text) sessionStorage.setItem(at, text);
    else sessionStorage.removeItem(at);
  } catch {
    if (text) fallback.set(at, text);
    else fallback.delete(at);
  }
}

/** Forgets everything kept for `person`: they signed out. */
export function forgetKept(person: string): void {
  const mine = `${PREFIX}${person}:`;
  // a Map may lose entries while it is walked: each is visited once
  for (const at of fallback.keys()) if (at.startsWith(mine)) fallback.delete(at);
  try {
    const keys = Array.from({ length: sessionStorage.length }, (_, i) => sessionStorage.key(i));
    for (const at of keys) if (at?.startsWith(mine)) sessionStorage.removeItem(at);
  } catch {
    // storage turned off: the page's memory above was all there was
  }
}
