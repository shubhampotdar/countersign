/** Where the seeded comments point: a cell of a workbook or a paragraph of a document. */
import { parseA1, type Anchor } from '../../src/engine';

/** A cell, as the app stores the anchor of a comment on it. */
export function cellAnchor(sheet: string, addr: string): Anchor {
  const { r, c } = parseA1(addr);
  return { sheet, addr, r, c };
}

/** The index of the first of `paragraphs` that starts with `prefix`. */
export function paragraphIndex(paragraphs: string[], prefix: string): number {
  const index = paragraphs.findIndex((text) => text.startsWith(prefix));
  if (index < 0) throw new Error(`Paragraph not found: ${prefix}`);
  return index;
}

/** The first of `paragraphs` that starts with `prefix`, with the excerpt the app shows for it. */
export function paragraphAnchor(paragraphs: string[], prefix: string): Anchor {
  const block = paragraphIndex(paragraphs, prefix);
  return { block, excerpt: paragraphs[block].slice(0, 80) };
}
