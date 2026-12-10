/**
 * Text typed into a box that outlives the page, kept for the person under `key` (made from
 * `KEPT`, kept.ts) until it is sent (set to ''), so a reload after a refusal does not lose what
 * they wrote. The text belongs to its key: a box that stays on screen while its key changes (a
 * cell's comment box as the person picks another cell) shows the new key's own text, and the old
 * key's text is there again on coming back.
 */
import { useReducer } from 'react';
import { readKept, writeKept } from '../kept';

export function useKeptText(key: string): [string, (text: string) => void] {
  // the store is the only copy, read for the current key on each render
  const [, redraw] = useReducer((n: number) => n + 1, 0);
  return [
    readKept(key),
    (next) => {
      writeKept(key, next);
      redraw();
    },
  ];
}
