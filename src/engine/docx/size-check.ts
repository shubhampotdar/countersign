/**
 * Counting a document's main part, in the engine's one scan of its XML
 * (`common/xml-scan.ts`), before the document reader parses it into a tree.
 * The tree holds an object for every node: each element, each attribute
 * (namespace declarations included) and each run of text, whatever its name
 * or prefix. So all of them count towards `documentNodes`; paragraphs (`p`
 * under any prefix, those in tables included) also count towards
 * `paragraphs`. The length of every run of text counts towards `text`, as
 * the reader holds each as a string.
 *
 * Comments, processing instructions and CDATA sections would be nodes too.
 * Word never writes them in a document's text, so they are refused there
 * rather than counted.
 */
import type { ScanProfile } from '../common/archive';
import { InvalidFileError } from '../common/errors';
import { checkLimit, type Limits } from '../common/limits';
import type { OtherMarkup, XmlAttributes, XmlHandler } from '../common/xml-scan';

/** The main part of a Word document. */
export const DOCUMENT_PART = 'word/document.xml';

/**
 * The XML parts a document's readers and writers parse: the main part, and
 * the package parts the stamp reads. Every other XML part (styles, settings,
 * custom XML...) is carried as verified bytes and never given to a parser. A
 * reader added for another part must add it here.
 */
export function documentReads(name: string): boolean {
  return (
    name === DOCUMENT_PART ||
    name === '[Content_Types].xml' ||
    name === 'docProps/custom.xml' ||
    /[.]rels$/i.test(name)
  );
}

const notWordMarkup = (kind: OtherMarkup): InvalidFileError =>
  new InvalidFileError(
    'unsupported',
    `The document's text holds ${kind === 'comment' ? 'an XML comment' : kind === 'cdata' ? 'a CDATA section' : 'a processing instruction'}, which Word never writes there; the engine reads documents only as Word writes them.`,
  );

/** Counts the nodes and paragraphs of the main part, refusing markup Word never writes there. */
class DocumentCount implements XmlHandler {
  private nodes = 0;
  private paragraphs = 0;
  private text = 0;

  constructor(private readonly limits: Limits) {}

  private add(n: number): void {
    const limit = this.limits.documentNodes;
    this.nodes += n;
    // a missing or non-numeric limit goes to the full check, which refuses it
    if (typeof limit !== 'number' || !(this.nodes <= limit))
      checkLimit(this.limits, 'documentNodes', this.nodes);
  }

  open(local: string, attributes: XmlAttributes): undefined {
    this.add(1 + attributes.count());
    if (local === 'p') checkLimit(this.limits, 'paragraphs', ++this.paragraphs);
    return undefined;
  }

  other(kind: OtherMarkup, units: number): void {
    if (kind !== 'text') throw notWordMarkup(kind);
    this.add(1);
    this.text += units;
    checkLimit(this.limits, 'text', this.text);
  }
}

/** The scan profile that enforces the document limits. */
export function documentSizeCheck(limits: Limits): ScanProfile {
  return {
    reads: documentReads,
    handlerFor: (name) => (name === DOCUMENT_PART ? new DocumentCount(limits) : undefined),
  };
}
