/**
 * Reading and editing an XML part as text, through the engine's own scanner
 * (`xml-scan.ts`) rather than through patterns. Elements are found by their
 * qualified names, at the byte offsets the scanner saw, so a comment, a CDATA
 * section, a quote of either kind, white space inside a tag or a longer name
 * that starts the same way can never make a reader see an element that is not
 * there, or miss one that is. Edits are splices at those offsets: everything
 * else in the part keeps its exact bytes.
 *
 * The readers and writers of package parts use this. `PATTERN_READERS` lists
 * the few patterns that remain and the rule that makes each one safe; none of
 * them reads a whole part.
 */
import { DEFAULT_LIMITS } from './limits';
import { attributesOf, escapeXml, setAttribute as setAttributeText, unescapeXml } from './xml';
import { scanXml, type XmlAttributes } from './xml-scan';

/** An element of a part, where the scanner found it. */
export interface XmlElement {
  /** the qualified name, as written */
  readonly name: string;
  /** 1 for the root */
  readonly level: number;
  /** the nearest enclosing element among those asked for */
  readonly parent: XmlElement | undefined;
  /** the elements asked for whose nearest enclosing one this is, in order */
  readonly children: XmlElement[];
  /** byte offsets: the start tag's `<`, the end of its name, just after its `>` */
  readonly start: number;
  readonly nameEnd: number;
  readonly openEnd: number;
  /** byte offsets: the end tag's `<` and just after its `>`; both `openEnd` for `<x/>` */
  closeStart: number;
  end: number;
  readonly empty: boolean;
}

/** A replacement of the bytes `[from, to)` of a part by `text`. */
export interface Splice {
  from: number;
  to: number;
  text: string;
}

/** The local part of a qualified name. */
function localOf(name: string): string {
  return name.slice(name.indexOf(':') + 1);
}

const LT = 0x3c;
/** Marks a name asked for in any prefix. */
const ANY = '*:';

/**
 * A part read once by the scanner, with the elements named `names` found in
 * it: qualified names exactly as written, or `*:local` for a local name in
 * any prefix or none. Throws what the scanner throws for anything that is not
 * plain XML.
 */
export class XmlText {
  readonly bytes: Buffer;
  /** the elements asked for, in document order */
  readonly elements: XmlElement[] = [];

  constructor(xml: string | Buffer, names: Iterable<string>, maxDepth = DEFAULT_LIMITS.depth) {
    this.bytes = typeof xml === 'string' ? Buffer.from(xml, 'utf8') : xml;
    const wanted = new Set(names);
    const anyPrefix = new Set([...wanted].filter((name) => name.startsWith(ANY)).map(localOf));
    const open: XmlElement[] = [];
    scanXml(
      this.bytes,
      {
        names: new Set([...wanted].map(localOf)),
        open: (local: string, tag: XmlAttributes) => {
          const name = tag.qualifiedName();
          if (!wanted.has(name) && !anyPrefix.has(local)) return undefined;
          const parent = open.at(-1);
          const element: XmlElement = {
            name,
            level: tag.level(),
            parent,
            children: [],
            start: tag.tagStart(),
            nameEnd: tag.nameEnd(),
            openEnd: tag.tagEnd(),
            closeStart: tag.tagEnd(),
            end: tag.tagEnd(),
            empty: tag.isEmpty(),
          };
          this.elements.push(element);
          parent?.children.push(element);
          open.push(element);
          return 'ignore';
        },
        close: (_local, _text, closeStart, end) => {
          const element = open.pop();
          if (!element) throw new Error('Engine invariant broken: an element closed twice');
          element.closeStart = closeStart;
          element.end = end;
        },
      },
      maxDepth,
    );
  }

  /** The root, when it is one of the elements asked for. */
  root(): XmlElement | undefined {
    const first = this.elements[0];
    return first?.level === 1 ? first : undefined;
  }

  /** Whether an element has this name (`*:local` for any prefix). */
  matches(element: XmlElement, name: string): boolean {
    return name.startsWith(ANY) ? localOf(element.name) === localOf(name) : element.name === name;
  }

  /** The elements with this name directly inside `parent`. */
  childrenOf(parent: XmlElement, name: string): XmlElement[] {
    return parent.children.filter(
      (element) => element.level === parent.level + 1 && this.matches(element, name),
    );
  }

  /** The first element with this name directly inside `parent`. */
  childOf(parent: XmlElement, name: string): XmlElement | undefined {
    return parent.children.find(
      (element) => element.level === parent.level + 1 && this.matches(element, name),
    );
  }

  /** The elements with this name anywhere in the part, in document order. */
  named(name: string): XmlElement[] {
    return this.elements.filter((element) => this.matches(element, name));
  }

  /** The text of the bytes `[from, to)`. */
  slice(from: number, to: number): string {
    return this.bytes.toString('utf8', from, to);
  }

  /** The whole element as written. */
  outer(element: XmlElement): string {
    return this.slice(element.start, element.end);
  }

  /** What is between the element's tags, as written; '' for `<x/>`. */
  inner(element: XmlElement): string {
    return this.slice(element.openEnd, element.closeStart);
  }

  /** The start tag's attribute text as written: from the end of the name to `>` or `/>`, leading space included. */
  attributeText(element: XmlElement): string {
    // only XML white space can stand before the tag's end, and trimEnd removes just that
    return this.slice(element.nameEnd, element.openEnd - (element.empty ? 2 : 1)).trimEnd();
  }

  /** The element's attributes by qualified name, values decoded. */
  attributes(element: XmlElement): Record<string, string> {
    const out = attributesOf(this.attributeText(element));
    for (const name of Object.keys(out)) out[name] = unescapeXml(out[name]);
    return out;
  }

  /** One attribute, decoded. */
  attribute(element: XmlElement, name: string): string | undefined {
    return this.attributes(element)[name];
  }

  /**
   * The element's text, references decoded; null when it holds anything but
   * text (an element, a comment, a CDATA section, an instruction).
   */
  textOf(element: XmlElement): string | null {
    const at = this.bytes.indexOf(LT, element.openEnd);
    if (at >= 0 && at < element.closeStart) return null;
    return unescapeXml(this.inner(element));
  }

  /** Whether the bytes `[from, to)` are only white space. */
  isBlank(from: number, to: number): boolean {
    for (let i = from; i < to; i++) {
      const byte = this.bytes[i];
      if (byte !== 0x20 && byte !== 0x09 && byte !== 0x0a && byte !== 0x0d) return false;
    }
    return true;
  }

  /**
   * Whether the element holds only the given children and white space: no
   * text, no other element, comment or instruction between them.
   */
  holdsOnly(element: XmlElement, children: readonly XmlElement[]): boolean {
    let at = element.openEnd;
    for (const child of children) {
      if (!this.isBlank(at, child.start)) return false;
      at = child.end;
    }
    return this.isBlank(at, element.closeStart);
  }

  /** The part with each splice made; splices must not overlap. */
  spliced(splices: readonly Splice[]): string {
    const ordered = splices.toSorted((x, y) => x.from - y.from || x.to - y.to);
    const out: string[] = [];
    let at = 0;
    for (const splice of ordered) {
      if (splice.from < at) throw new Error('Engine invariant broken: overlapping XML edits');
      out.push(this.slice(at, splice.from), splice.text);
      at = splice.to;
    }
    out.push(this.slice(at, this.bytes.length));
    return out.join('');
  }

  /**
   * The splice that puts `text` at the end of an element's content, turning
   * `<x/>` into `<x>text</x>` when it is empty.
   */
  appendTo(element: XmlElement, text: string): Splice {
    if (!element.empty) return { from: element.closeStart, to: element.closeStart, text };
    return { from: element.openEnd - 2, to: element.openEnd, text: `>${text}</${element.name}>` };
  }

  /** The splice that sets (or removes, with null) one attribute of an element; `value` is escaped here. */
  setAttribute(element: XmlElement, name: string, value: string | null): Splice {
    const from = element.nameEnd;
    const to = element.openEnd - (element.empty ? 2 : 1);
    const text = this.slice(from, to);
    const trimmed = text.trimEnd();
    const updated = setAttributeText(trimmed, name, value === null ? null : escapeXml(value));
    return { from, to, text: updated + text.slice(trimmed.length) };
  }
}

/**
 * Every pattern that still reads XML text, what it reads, and the rule that
 * makes it safe. None of them reads a whole part: each reads text the scanner
 * has already cut out at an element's offsets and checked. A test holds each
 * one against a real XML parser on generated input.
 */
export const PATTERN_READERS: ReadonlyArray<{
  reader: string;
  reads: string;
  safeBecause: string;
}> = [
  {
    reader: 'common/xml.ts attributeSpans (attributesOf, setAttribute)',
    reads:
      'the attribute text of one start tag, from XmlText.attributeText or a tag the engine wrote',
    safeBecause:
      'the scanner has checked the tag: names, `=`, values in either quote without `<`, no repeats. The tokenizer finds each `=` once, reads the name before it and the quoted value after it, and every step moves forward',
  },
  {
    reader: 'common/xml.ts unescapeXml',
    reads:
      'an attribute value, or the text of an element that XmlText.textOf found to hold no markup',
    safeBecause:
      'the scanner allows only the five predefined references and character references, which are exactly the ones it replaces',
  },
  {
    reader: 'xlsx/shift-refs.ts DIGITS',
    reads: 'the text of an <xdr:row> or <xdr:rowOff> element, from XmlText.textOf',
    safeBecause: 'it is matched whole (^…$), so it accepts only a number',
  },
  {
    reader: 'xlsx/sheet-xml.ts CELL_ADDRESS',
    reads: 'the decoded `r` attribute of a <c> element',
    safeBecause: 'it is matched whole (^…$), so it accepts only an A1 address',
  },
];
