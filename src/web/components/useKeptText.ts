/**
 * Text typed into a box that outlives the page: kept in this tab's session storage under `key`
 * until it is sent (set to ''), so a reload after a refusal does not lose what the person wrote.
 * Session storage stays in this tab and goes when it closes.
 */
import { useState } from 'react';

function read(key: string): string {
  try {
    return sessionStorage.getItem(key) ?? '';
  } catch {
    // storage turned off in the browser: the box works as one that forgets
    return '';
  }
}

function write(key: string, text: string): void {
  try {
    if (text) sessionStorage.setItem(key, text);
    else sessionStorage.removeItem(key);
  } catch {
    // as above: nothing kept, nothing lost from the box itself
  }
}

export function useKeptText(key: string): [string, (text: string) => void] {
  const [text, setText] = useState(() => read(key));
  return [
    text,
    (next) => {
      setText(next);
      write(key, next);
    },
  ];
}

export const keptStorage = { read, write };
