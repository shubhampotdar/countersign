/** Cell addresses and selections: A1 notation, the keys sheet models use, and plain axes. */
import type { AxisEntry } from '../../../engine/browser';

const LETTERS_IN_ALPHABET = 26;
const CHAR_CODE_A = 65;

/** 1 → "A", 27 → "AA". */
export function colLetters(col: number): string {
  let letters = '';
  for (let n = col; n > 0; n = Math.floor((n - 1) / LETTERS_IN_ALPHABET)) {
    letters = String.fromCharCode(CHAR_CODE_A + ((n - 1) % LETTERS_IN_ALPHABET)) + letters;
  }
  return letters;
}

/** "A" → 1, "AA" → 27: the inverse of colLetters. */
export function columnNumber(letters: string): number {
  let col = 0;
  for (const letter of letters) {
    col = col * LETTERS_IN_ALPHABET + (letter.charCodeAt(0) - CHAR_CODE_A + 1);
  }
  return col;
}

/** "B4", "$B$4" or the first cell of "B4:C9" → row and column; null for anything else. */
export function parseA1(address: string): { r: number; c: number } | null {
  const match = /^\$?([A-Z]+)\$?(\d+)(?::|$)/.exec(address);
  return match ? { r: Number(match[2]), c: columnNumber(match[1]) } : null;
}

/** A1-style address of a cell. */
export function a1(r: number, c: number): string {
  return `${colLetters(c)}${r}`;
}

/** The key a sheet model stores a cell under. */
export function cellKey(r: number, c: number): string {
  return `${r}:${c}`;
}

/** A cell on one side of the diff: new-sheet coordinates, or old ones for deleted rows and columns. */
export interface Selection {
  r: number;
  c: number;
  side: 'new' | 'old';
}

/** One row or column on both sides, as the grid shows it when nothing was inserted or deleted. */
export function plainAxis(count: number, extra = 0): AxisEntry[] {
  const axis: AxisEntry[] = [];
  for (let i = 1; i <= count + extra; i++) axis.push({ old: i, new: i, status: 'same' });
  return axis;
}

/** A run of cells to outline, in new-sheet coordinates. */
export interface CellRange {
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}
