/**
 * Everything the app keeps in the browser between pages: text typed and not yet sent, the
 * editor's unsaved edits, a returned copy the server holds, a save whose answer is awaited, a pause the server asked for. All of it
 * belongs to a person. Each key carries the person's id, so on a shared browser nobody sees what
 * someone else typed; signing out forgets that person's things; a session that ended (not a
 * sign-out) keeps them, for that same person only, when they sign in again.
 *
 * One store: this page's memory, always written and always read first, and a copy in this tab's
 * session storage, which survives a reload and goes when the tab closes. Work that is costly to
 * lose outlasts the tab (`LASTING`): the editor's unsaved edits and a merge's decisions, with the
 * writes awaited for them, are copied to the browser's local storage instead, so closing the tab
 * and coming back finds them; they go when the person saves, merges, discards or signs out. When the browser refuses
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
  /** the decisions made on a change request's merge page, not yet merged */
  decisions: (crId: number): string => `decisions:${crId}`,
} as const;

/**
 * What outlasts the tab: the editor's edits and a save awaited for them, a merge's decisions and a
 * merge awaited. Kept in local storage, so closing the tab loses none of it.
 */
const LASTING = /^(editor|attempt|decisions|keyed:merge):/;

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

/** The places kept that outlast the tab, by where they are stored. */
const lastingAt = new Set<string>();

function stored(person: string, key: string): string {
  const at = `${PREFIX}${person}:${key}`;
  if (LASTING.test(key)) lastingAt.add(at);
  return at;
}

/** Where a copy is kept: local storage for what outlasts the tab, this tab's otherwise. */
function storageOf(at: string): Storage {
  return lastingAt.has(at) ? localStorage : sessionStorage;
}

/** The copy that survives a reload, or null when the browser will not give it. */
function fromStorage(at: string): string | null {
  try {
    return storageOf(at).getItem(at);
  } catch {
    return null;
  }
}

/**
 * Places whose last write storage refused: only these are written again when storage works. A
 * place written fine is never written again unasked, so showing a tab does not put its copy back
 * over what another tab of the person wrote since.
 */
const unwritten = new Set<string>();

/** Writes one copy; false when storage refuses it. */
function copied(at: string, text: string): boolean {
  try {
    if (text) storageOf(at).setItem(at, text);
    else storageOf(at).removeItem(at);
    unwritten.delete(at);
    return true;
  } catch {
    unwritten.add(at);
    return false;
  }
}

/** Every copy kept for a person in one storage, forgotten; false when storage refused. */
function forgetIn(storage: () => Storage, mine: string): boolean {
  try {
    const area = storage();
    const keys = Array.from({ length: area.length }, (_, i) => area.key(i));
    for (const at of keys) {
      if (!at?.startsWith(mine)) continue;
      // forgotten here even if storage will not let it go
      memory.set(at, '');
      area.removeItem(at);
    }
    return true;
  } catch {
    return false;
  }
}

/** Every copy this page holds, written to storage again: true when storage took them all. */
function copiedAll(): boolean {
  let all = true;
  for (const at of unwritten) all = copied(at, memory.get(at) ?? '') && all;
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
  if (text !== '' && wroteSince(at)) tellWrittenElsewhere(key);
  memory.set(at, text);
  toStorage(at, text);
}

/**
 * Whether another tab wrote this place, shared by the person's tabs, since this page last read or
 * wrote it: this page's write now puts its own over that tab's, which a reload of either finds no
 * more. The tab writing is told, as the other is (`onStorage`).
 */
function wroteSince(at: string): boolean {
  if (!lastingAt.has(at)) return false;
  const theirs = fromStorage(at);
  return Boolean(theirs) && theirs !== (memory.get(at) ?? '');
}

/** Forgets everything kept for `person` in this page, this tab and past it. */
function forgetHere(person: string): void {
  const mine = `${PREFIX}${person}:`;
  for (const at of memory.keys()) if (at.startsWith(mine)) memory.set(at, '');
  const tab = forgetIn(() => sessionStorage, mine);
  const lasting = forgetIn(() => localStorage, mine);
  if (!tab || !lasting) setFailing(true);
}

/**
 * Set (and at once removed) in local storage when a person signs out: the browser tells their
 * other tabs, which forget what they hold for them too. Without it, a tab shown again after the
 * sign-out wrote its copies back (`checkKept`), and they stayed on a shared browser.
 */
const SIGNED_OUT = 'kept-signed-out';

/** Forgets everything kept for `person`, in this tab, past it, and in their other tabs: they signed out. */
export function forgetKept(person: string): void {
  forgetHere(person);
  try {
    localStorage.setItem(SIGNED_OUT, `${person} ${Date.now()}`);
    localStorage.removeItem(SIGNED_OUT);
  } catch {
    // storage refused: the other tabs hear of it when they next ask the server who is signed in
  }
}

const signedOutElsewhere = new Set<(person: string) => void>();

/** Tells `listener` when a person signs out in another tab; the returned function stops telling it. */
export function onSignedOutElsewhere(listener: (person: string) => void): () => void {
  signedOutElsewhere.add(listener);
  return () => signedOutElsewhere.delete(listener);
}

const writtenElsewhere = new Map<string, Set<() => void>>();

/**
 * Tells `listener` when another tab of the same person writes something different under `key`
 * (the editor's edits for a draft open in two tabs): each tab keeps only its own, and the last to
 * write is what a reload finds, so the page says so rather than lose one tab's edits quietly.
 */
export function onKeptElsewhere(key: string, listener: () => void): () => void {
  const listening = writtenElsewhere.get(key) ?? new Set();
  listening.add(listener);
  writtenElsewhere.set(key, listening);
  return () => listening.delete(listener);
}

/** Another tab changed local storage: a sign-out there, or the same work written there too. */
function onStorage(event: StorageEvent): void {
  if (event.key === SIGNED_OUT && event.newValue) {
    const [person] = event.newValue.split(' ');
    forgetHere(person);
    // nothing more is kept for them from this tab, whatever its page still shows
    if (owner === person) owner = null;
    for (const listener of signedOutElsewhere) listener(person);
    return;
  }
  if (owner === null || event.newValue === null || !event.key) return;
  const mine = `${PREFIX}${owner}:`;
  if (!event.key.startsWith(mine)) return;
  const held = memory.get(event.key);
  if (!held || held === event.newValue) return;
  tellWrittenElsewhere(event.key.slice(mine.length));
}

function tellWrittenElsewhere(key: string): void {
  for (const listener of writtenElsewhere.get(key) ?? []) listener();
}

if (typeof window !== 'undefined') window.addEventListener('storage', onStorage);

/** What signing out would lose, counted by kind: unsaved edits, merge decisions, text not yet sent. */
export interface KeptWork {
  /** drafts with unsaved edits in the editor */
  readonly drafts: number;
  /** change requests whose merge decisions are not yet merged */
  readonly merges: number;
  /** comments, replies, review notes and requests for review typed and not yet sent */
  readonly texts: number;
  /** of all these, how many only the person's other tabs of this browser hold (kept-tabs.ts) */
  readonly elsewhere?: number;
}

/** The kind of work a key holds; null for what is only bookkeeping (a pause, an awaited answer). */
export function workOf(key: string): 'drafts' | 'merges' | 'texts' | null {
  if (key.startsWith('editor:')) return 'drafts';
  if (key.startsWith('decisions:')) return 'merges';
  return /^(comment|reply|review|ask-review|placed-copy):/.test(key) ? 'texts' : null;
}

/** Every place kept for a person in one storage with something in it; none when storage refuses. */
function storedFor(storage: () => Storage, mine: string): string[] {
  try {
    const area = storage();
    return Array.from({ length: area.length }, (_, i) => area.key(i)).filter(
      (at): at is string => at !== null && at.startsWith(mine) && Boolean(area.getItem(at)),
    );
  } catch {
    return [];
  }
}

/**
 * The work kept for `person` that signing out would forget: in this page, this tab, and what their
 * other tabs keep past the tab. Asked before signing out, so it is said what would be lost.
 */
export function keptWork(person: string): KeptWork {
  const mine = `${PREFIX}${person}:`;
  const places = new Set([
    ...heldFor(person).map(([at]) => at),
    ...storedFor(() => sessionStorage, mine),
    ...storedFor(() => localStorage, mine),
  ]);
  // forgotten in this page, though storage would not let it go
  for (const at of places) if (memory.get(at) === '') places.delete(at);
  const work = { drafts: 0, merges: 0, texts: 0 };
  for (const at of places) {
    const kind = workOf(at.slice(mine.length));
    if (kind) work[kind] += 1;
  }
  return work;
}

/**
 * What this tab keeps for `person`, as other tabs are told it (kept-tabs.ts): each place, its key
 * past the person's prefix, with its text. This page's copies, this tab's session storage, and
 * local storage, which every tab shares (so the asker counts a place there once, by its text).
 */
export function keptHereFor(person: string): [string, string][] {
  const mine = `${PREFIX}${person}:`;
  const places = new Set([
    ...heldFor(person).map(([at]) => at),
    ...storedFor(() => sessionStorage, mine),
    ...storedFor(() => localStorage, mine),
  ]);
  return [...places].flatMap((at): [string, string][] => {
    const text = memory.get(at) ?? fromStorage(at) ?? '';
    return text === '' ? [] : [[at.slice(mine.length), text]];
  });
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
