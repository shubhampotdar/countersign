/** Wording helpers for the summaries and messages the engine writes. */

/** "1 paragraph", "3 paragraphs"; `many` for words that do not just add an s. */
export function plural(n: number, one: string, many = `${one}s`): string {
  return `${n} ${n === 1 ? one : many}`;
}
