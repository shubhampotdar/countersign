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
 * the places where people type say that a reload will lose their text (`useKeptFailing`), for as
 * long as it would: the note is the result of the last write, checked again when the tab is shown.
 * Anything that promises typed text is kept asks `keptAcrossReload`, never assumes it.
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
  /** another keyed write whose answer is awaited: a merge, an upload, a new file, a placed copy */
  keyed: (write: 'merge' | 'upload' | 'add-file' | 'place', id: number): string =>
    `keyed:${write}:${id}`,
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

/** The last write to storage was refused: what is typed now lives in this page only. */
let failing = false;
const listeners = new Set<() => void>();

function setFailing(now: boolean): void {
  if (now === failing) return;
  failing = now;
  for (const listener of listeners) listener();
}

/** Called as a person's pages start: what is read and written from now on is theirs. */
export function keepFor(person: string | null): void {
  owner = person;
}

const stored = (person: string, key: string): string => `${PREFIX}${person}:${key}`;

/** The copy that survives a reload, or null when the browser will not give it. */
function fromStorage(at: string): string | null {
  try {
    return sessionStorage.getItem(at);
  } catch {
    return null;
  }
}

/** Writes one copy; false when storage refuses it. */
function copied(at: string, text: string): boolean {
  try {
    if (text) sessionStorage.setItem(at, text);
    else sessionStorage.removeItem(at);
    return true;
  } catch {
    return false;
  }
}

/** Every copy this page holds, written to storage again: true when storage took them all. */
function copiedAll(): boolean {
  let all = true;
  for (const [at, text] of memory) all = copied(at, text) && all;
  return all;
}

function toStorage(at: string, text: string): void {
  if (!copied(at, text)) setFailing(true);
  // storage works again: what was typed while it did not is copied now, so a reload keeps it
  else if (failing) setFailing(!copiedAll());
}

/** Storage tried again (the tab is shown): the note on typing says what is true now. */
export function checkKept(): void {
  setFailing(!copiedAll());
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
    setFailing(true);
  }
}

/** What is kept for `person` in this page: the copies held, with something in them. */
function heldFor(person: string): [string, string][] {
  const mine = `${PREFIX}${person}:`;
  return [...memory].filter(([at, text]) => at.startsWith(mine) && text !== '');
}

/** Whether anything typed (or edited) is kept for `person` in this page. */
export function keptAnything(person: string | null = owner): boolean {
  return person !== null && heldFor(person).length > 0;
}

/**
 * Whether everything kept for `person` would be there after a reload: each copy this page holds
 * is in storage as it is here (by default, for the person using the app now). What a notice says
 * about kept text is taken from this.
 */
export function keptAcrossReload(person: string | null = owner): boolean {
  return person === null || heldFor(person).every(([at, text]) => fromStorage(at) === text);
}

/** Whether storage has refused what was typed: a reload would lose it. */
export function keptFailing(): boolean {
  return failing;
}

function onShown(): void {
  if (document.visibilityState === 'visible') checkKept();
}

/**
 * Tells `listener` when storage starts or stops refusing; the returned function stops telling
 * it. While anyone listens, storage is tried again each time the tab is shown.
 */
export function onKeptFailing(listener: () => void): () => void {
  if (listeners.size === 0) document.addEventListener('visibilitychange', onShown);
  listeners.add(listener);
  return () => {
    listeners.delete(listener);
    if (listeners.size === 0) document.removeEventListener('visibilitychange', onShown);
  };
}

/**
 * The page loaded again, for tests that reload without a browser: this page's memory goes, and
 * what storage kept is what is read from now on.
 */
export function pageLoadedAgain(): void {
  memory.clear();
  failing = false;
}
