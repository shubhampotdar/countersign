/**
 * Counting a document's paragraphs before its XML is parsed into a tree, whose
 * memory grows with every paragraph. Paragraphs in tables are counted too.
 */
import type { EntryVisitor } from '../common/archive';
import { checkLimit, type Limits } from '../common/limits';
import { countElements } from '../common/xml';

/** The main part of a Word document. */
export const DOCUMENT_PART = 'word/document.xml';

/** A visitor for `checkArchive` that enforces the paragraph limit. */
export function documentSizeCheck(limits: Limits): EntryVisitor {
  return (name, content) => {
    if (name !== DOCUMENT_PART) return;
    // the markup counted is ASCII, which this decoding keeps whatever the text around it
    checkLimit(limits, 'paragraphs', countElements(content.toString('latin1'), 'w:p'));
  };
}
