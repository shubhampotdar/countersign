/**
 * The browser's storage, as a test sets it: working, full (every write refused, as a browser over
 * its quota does), or throwing on any access (storage turned off). The tab's session storage and
 * the local storage that outlasts it are set alike; closing the tab keeps only the local one. The only test
 * file that touches storage; everything else goes through kept.ts (see no-direct-storage.test.ts).
 */
import { pageLoadedAgain } from '../../src/web/kept';

export type StorageMode = 'working' | 'full' | 'throwing';
export const STORAGE_MODES: readonly StorageMode[] = ['working', 'full', 'throwing'];

/** A Storage kept in a Map: the browser's, minus what tests do not need. */
class MapStorage implements Storage {
  readonly items = new Map<string, string>();
  constructor(public refusesWrites: boolean) {}
  get length(): number {
    return this.items.size;
  }
  key(index: number): string | null {
    return [...this.items.keys()][index] ?? null;
  }
  getItem(key: string): string | null {
    return this.items.get(key) ?? null;
  }
  setItem(key: string, value: string): void {
    if (this.refusesWrites)
      throw new DOMException('The quota has been exceeded.', 'QuotaExceededError');
    this.items.set(key, value);
  }
  removeItem(key: string): void {
    this.items.delete(key);
  }
  clear(): void {
    this.items.clear();
  }
}

let current: MapStorage | null = null;
let lasting: MapStorage | null = null;
let mode: StorageMode = 'working';

function made(): MapStorage | null {
  return mode === 'throwing' ? null : new MapStorage(mode === 'full');
}

function serve(name: 'sessionStorage' | 'localStorage', area: () => MapStorage | null): void {
  Object.defineProperty(window, name, {
    configurable: true,
    get: () => {
      const storage = area();
      if (!storage) throw new DOMException('Storage is turned off.', 'SecurityError');
      return storage;
    },
  });
}

/** A fresh, empty tab in `as`: nothing kept in storage or in the page's memory. */
export function freshTab(as: StorageMode = 'working'): void {
  mode = as;
  current = made();
  lasting = made();
  serve('sessionStorage', () => current);
  serve('localStorage', () => lasting);
  pageLoadedAgain();
}

/** The page loads again in the same tab: its memory goes, storage stays. */
export function reloadTab(): void {
  pageLoadedAgain();
}

/** The tab is closed and the app opened again in a new one: only local storage is left. */
export function closeTab(): void {
  current = made();
  pageLoadedAgain();
}

/** Everything storage holds now, as text, to check what it does not hold. */
export function storedText(): string {
  return JSON.stringify({
    ...(current ? Object.fromEntries(current.items) : {}),
    ...(lasting ? Object.fromEntries(lasting.items) : {}),
  });
}

/** The browser makes room, or storage is turned back on: writes go through again. */
export function storageWorksAgain(): void {
  mode = 'working';
  if (current) current.refusesWrites = false;
  else current = made();
  if (lasting) lasting.refusesWrites = false;
  else lasting = made();
}

/** Another tab of the browser writes `text` under `at` in the storage every tab shares. */
export function writtenByAnotherTab(at: string, text: string): void {
  lasting?.items.set(at, text);
}

/** What the storage every tab shares holds under `at`, as a reload of any tab reads it. */
export function sharedText(at: string): string | null {
  return lasting?.items.get(at) ?? null;
}
