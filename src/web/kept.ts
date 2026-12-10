/**
 * Everything the app keeps in the browser between pages: text typed and not yet sent, the
 * editor's unsaved edits, a returned copy the server holds, a save whose answer is awaited, a pause the server asked for. All of it
 * belongs to a person. Each key carries the person's id, so on a shared browser nobody sees what
 * someone else typed; signing out forgets that person's things; a session that ended (not a
 * sign-out) keeps them, for that same person only, when they sign in again.
 *
 * One store: this page's memory, always written and always read first, and a copy in this tab's
 * session storage, which survives a reload and goes when the tab closes. When the browser refuses
 * storage (full, turned off, throwing on any access), the app works as before inside the page, and
 * the places where people type say once that a reload will lose their text (`useKeptFailing`).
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

/**
 * This page's copy of everything kept: the store read first. '' marks something forgotten, so a
 * copy storage could not remove is not read back.
 */
const memory = new Map<string, string>();

/** The person things are kept for now; nobody before anyone is known. */
let owner: string | null = null;

/** Storage refused a write: what is typed now lives in this page only. */
let failing = false;
const listeners = new Set<() => void>();

/** Called as a person's pages start: what is read and written from now on is theirs. */
export function keepFor(person: string | null): void {
  owner = person;
}

const stored = (person: string, key: string): string => `${PREFIX}${person}:${key}`;

function storageFailed(): void {
  if (failing) return;
  failing = true;
  for (const listener of listeners) listener();
}

/** The copy that survives a reload, or null when the browser will not give it. */
function fromStorage(at: string): string | null {
  try {
    return sessionStorage.getItem(at);
  } catch {
    return null;
  }
}

function toStorage(at: string, text: string): void {
  try {
    if (text) sessionStorage.setItem(at, text);
    else sessionStorage.removeItem(at);
  } catch {
    storageFailed();
  }
}

/** What is kept under `key` for the person using the app now; '' when nothing (or nobody). */
export function readKept(key: string): string {
  if (owner === null) return '';
  const at = stored(owner, key);
  const held = memory.get(at);
  if (held !== undefined) return held;
  // first read since the page loaded: the copy that survived the reload, if any
  const survived = fromStorage(at) ?? '';
  memory.set(at, survived);
  return survived;
}

/** Keeps `text` under `key` for the person using the app now; '' forgets it. */
export function writeKept(key: string, text: string): void {
  if (owner === null) return;
  const at = stored(owner, key);
  memory.set(at, text);
  toStorage(at, text);
}

/** Forgets everything kept for `person`: they signed out. */
export function forgetKept(person: string): void {
  const mine = `${PREFIX}${person}:`;
  for (const at of memory.keys()) if (at.startsWith(mine)) memory.set(at, '');
  try {
    const keys = Array.from({ length: sessionStorage.length }, (_, i) => sessionStorage.key(i));
    for (const at of keys) {
      if (!at?.startsWith(mine)) continue;
      // forgotten here even if storage will not let it go
      memory.set(at, '');
      sessionStorage.removeItem(at);
    }
  } catch {
    storageFailed();
  }
}

/** Whether storage has refused what was typed: a reload would lose it. */
export function keptFailing(): boolean {
  return failing;
}

/** Tells `listener` once storage refuses; the returned function stops telling it. */
export function onKeptFailing(listener: () => void): () => void {
  listeners.add(listener);
  return () => listeners.delete(listener);
}

/**
 * The page loaded again, for tests that reload without a browser: this page's memory goes, and
 * what storage kept is what is read from now on.
 */
export function pageLoadedAgain(): void {
  memory.clear();
  failing = false;
}
