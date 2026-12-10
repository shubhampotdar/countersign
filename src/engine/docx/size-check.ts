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
 * the package parts the stamp reads, and the settings. Every other XML part (styles,
 * custom XML...) is carried as verified bytes and never given to a parser. A
 * reader added for another part must add it here.
 */
export const isItemPart = (name: string): boolean =>
  /^word\/(header\d*|footer\d*|footnotes|endnotes)\.xml$/i.test(name);

export function documentReads(name: string): boolean {
  return (
    name === DOCUMENT_PART ||
    isItemPart(name) ||
    // its page switches (odd and even pages), merged by page-setup.ts
    name === 'word/settings.xml' ||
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

  constructor(
    private readonly limits: Limits,
    /** whether paragraphs count against the paragraph limit: the body's do, headers' and notes' do not */
    private readonly paragraphsCount = true,
  ) {}

  private add(n: number): void {
    const limit = this.limits.documentNodes;
    this.nodes += n;
    // a missing or non-numeric limit goes to the full check, which refuses it
    if (typeof limit !== 'number' || !(this.nodes <= limit))
      checkLimit(this.limits, 'documentNodes', this.nodes);
  }

  open(local: string, attributes: XmlAttributes): undefined {
    this.add(1 + attributes.count());
    if (local === 'p' && this.paragraphsCount)
      checkLimit(this.limits, 'paragraphs', ++this.paragraphs);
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
  // headers, footers and notes, counted together against the same limits as the body
  let items: DocumentCount | undefined;
  return {
    reads: documentReads,
    handlerFor: (name) =>
      name === DOCUMENT_PART
        ? new DocumentCount(limits)
        : isItemPart(name)
          ? (items ??= new DocumentCount(limits, false))
          : undefined,
  };
}
