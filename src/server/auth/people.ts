/** How a new person looks in the app before they change anything: initials and a colour. */
import { createHash } from 'node:crypto';

/** Colours with enough contrast for white initials (WCAG AA for large text). */
const COLORS = ['#2563eb', '#0d9488', '#9333ea', '#c2410c', '#b45309', '#be123c', '#4d7c0f'];

/** "Priya Raman" → "PR"; "Prince" → "P". */
export function initialsOf(name: string): string {
  const words = name.trim().split(/\s+/).filter(Boolean);
  const letters = words.length > 1 ? [words[0], words[words.length - 1]] : words;
  return letters.map((word) => [...word][0]?.toUpperCase() ?? '').join('');
}

/** The same colour for the same person, every time. */
export function colorFor(id: string): string {
  return COLORS[createHash('sha256').update(id).digest()[0] % COLORS.length];
}
