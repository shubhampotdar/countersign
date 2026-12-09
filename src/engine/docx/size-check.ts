/**
 * Counting a document's main part, in the engine's one scan of its XML
 * (`common/xml-scan.ts`), before the document reader parses it into a tree.
 * The tree costs memory for every element, whatever its name or prefix, so
 * every element counts towards `documentElements`; paragraphs (`p` under any
 * prefix, those in tables included) also count towards `paragraphs`.
 */
import type { ScanProfile } from '../common/archive';
import { checkLimit, type Limits } from '../common/limits';
import type { XmlHandler } from '../common/xml-scan';

/** The main part of a Word document. */
export const DOCUMENT_PART = 'word/document.xml';

/** The scan profile that enforces the document limits. */
export function documentSizeCheck(limits: Limits): ScanProfile {
  let paragraphs = 0;
  const paragraphCount: XmlHandler = {
    names: new Set(['p']),
    open() {
      checkLimit(limits, 'paragraphs', ++paragraphs);
      return undefined;
    },
  };
  return {
    handlerFor: (name) => (name === DOCUMENT_PART ? paragraphCount : undefined),
    scanned(name, elements) {
      if (name === DOCUMENT_PART) checkLimit(limits, 'documentElements', elements);
    },
  };
}
