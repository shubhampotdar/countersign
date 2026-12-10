/**
 * Text typed into a box that outlives the page: kept in this tab's session storage under `key`
 * until it is sent (set to ''), so a reload after a refusal does not lose what the person wrote.
 * The text belongs to its key: a box that stays on screen while its key changes (a cell's comment
 * box as the person picks another cell) shows the new key's own text, and the old key's text is
 * there again on coming back. Session storage stays in this tab and goes when it closes.
 */
import { useReducer } from 'react';

/** Where text is kept when the browser has session storage turned off: for this page only. */
const fallback = new Map<string, string>();

function read(key: string): string {
  try {
    return sessionStorage.getItem(key) ?? '';
  } catch {
    // storage turned off in the browser: kept for as long as the page is open
    return fallback.get(key) ?? '';
  }
}

function write(key: string, text: string): void {
  try {
    if (text) sessionStorage.setItem(key, text);
    else sessionStorage.removeItem(key);
  } catch {
    if (text) fallback.set(key, text);
    else fallback.delete(key);
  }
}

export function useKeptText(key: string): [string, (text: string) => void] {
  // the store is the only copy, read for the current key on each render
  const [, redraw] = useReducer((n: number) => n + 1, 0);
  return [
    read(key),
    (next) => {
      write(key, next);
      redraw();
    },
  ];
}

export const keptStorage = { read, write };
