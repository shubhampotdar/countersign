/**
 * The browser's session storage, as a test sets it: working, full (every write refused, as a
 * browser over its quota does), or throwing on any access (storage turned off). The only test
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

/** A fresh, empty tab in `mode`: nothing kept in storage or in the page's memory. */
export function freshTab(mode: StorageMode = 'working'): void {
  current = mode === 'throwing' ? null : new MapStorage(mode === 'full');
  Object.defineProperty(window, 'sessionStorage', {
    configurable: true,
    get: () => {
      if (!current) throw new DOMException('Storage is turned off.', 'SecurityError');
      return current;
    },
  });
  pageLoadedAgain();
}

/** The page loads again in the same tab: its memory goes, storage stays. */
export function reloadTab(): void {
  pageLoadedAgain();
}

/** Everything storage holds now, as text, to check what it does not hold. */
export function storedText(): string {
  return JSON.stringify(current ? Object.fromEntries(current.items) : {});
}

/** The browser makes room, or storage is turned back on: writes go through again. */
export function storageWorksAgain(): void {
  if (current) current.refusesWrites = false;
  else freshStorage();
}

/** Storage that was turned off is on again, empty, without the page loading again. */
function freshStorage(): void {
  const storage = new MapStorage(false);
  current = storage;
}
