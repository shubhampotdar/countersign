/**
 * One strict, linear pass over an XML part before any parser reads it. It
 * checks that the part is XML of the plain kind Office writes, and tells a
 * handler about the elements it watches, so what a file declares is counted
 * by the same reading that checks it.
 *
 * Strict means: the part is UTF-8; tags close and end tags match; names are
 * ASCII; attributes are quoted, never repeated and hold no `<`;
 * references are to the five entities XML predefines or to real characters;
 * only white space stands outside the root; and there is no document type
 * declaration. Anything else is refused, so the parsers that read the part
 * afterwards (ExcelJS's saxes, xmldom, the writers' XmlText) see the elements
 * this pass counted and no others.
 *
 * Linear means: every byte is looked at a bounded number of times. Text is
 * skipped with native searches whose results are kept until the scan passes
 * them, and nothing searches backwards or twice.
 */
import { isUtf8 } from 'node:buffer';
import { InvalidFileError } from './errors';
import { EngineLimitError } from './limits';
import { forward } from './must';

/** What a handler wants done with the text inside an element it watches. */
export type TextMode =
  /** nothing */
  | 'ignore'
  /** its length in UTF-16 code units, references decoded, child elements' text included */
  | 'count'
  /** the text itself, references decoded; a child element, comment, CDATA section or processing instruction inside is refused */
  | 'collect'
  /** as `collect`, and a character reference is refused too: for text the engine counts in */
  | 'collect-plain';

/** The element being opened and its attributes; valid only during `XmlHandler.open`. */
export interface XmlAttributes {
  /** The element's name as written, prefix included. */
  qualifiedName(): string;
  /** The value as written, one character per byte, references not decoded. */
  raw(name: string): string | undefined;
  /** The value, references decoded. */
  text(name: string): string | undefined;
  /** How many attributes the element has, namespace declarations included. */
  count(): number;
  /** The length of its longest attribute value, in UTF-16 code units, references decoded. */
  longest(): number;
  /** Byte offsets in the part: the tag's `<`, the end of its name, and just after its `>`. */
  tagStart(): number;
  nameEnd(): number;
  tagEnd(): number;
  /** Whether the tag is an empty-element tag (`<x/>`). */
  isEmpty(): boolean;
  /** How deep the element is: 1 for the root. */
  level(): number;
}

/** Markup other than elements that a parser makes a node of. */
export type OtherMarkup =
  /** a run of text (references included) between two tags inside the root */
  | 'text'
  | 'comment'
  /** a processing instruction other than the XML declaration */
  | 'instruction'
  | 'cdata';

export interface XmlHandler {
  /** Local names (after any prefix) of the elements to watch; every element when absent. */
  readonly names?: ReadonlySet<string>;
  /**
   * A watched element opens. Returning a mode asks for its text and for
   * `close` when it closes; returning nothing leaves the element there.
   */
  open(local: string, attributes: XmlAttributes): TextMode | undefined;
  /**
   * A watched element whose `open` returned a mode closes, with the length or
   * text the mode asked for, and the byte offsets of its end tag (`<` and just
   * after `>`; both the end of the start tag for an empty-element tag).
   */
  close?(local: string, text: number | string | undefined, closeStart: number, end: number): void;
  /**
   * Each text run, comment, processing instruction and CDATA section, wherever
   * it stands; a text run comes with its length in UTF-16 code units,
   * references decoded.
   */
  other?(kind: OtherMarkup, units: number): void;
}

/** No Office element has more than a few dozen attributes; Word's root has about forty. */
export const MAX_ATTRIBUTES = 256;
/** `&#x0010FFFF;` is 12 bytes; no reference Office writes is longer. */
const MAX_REFERENCE = 12;
const MAX_CODE_POINT = 0x10ffff;
/** Watched names are short; a longer name is never one of them. */
const MAX_WATCHED_NAME = 31;

const LT = 0x3c;
const GT = 0x3e;
const AMP = 0x26;
const SEMICOLON = 0x3b;
const SLASH = 0x2f;
const QUESTION = 0x3f;
const BANG = 0x21;
const EQUALS = 0x3d;
const DOUBLE_QUOTE = 0x22;
const SINGLE_QUOTE = 0x27;
const COLON = 0x3a;
const HASH = 0x23;
const LOWER_X = 0x78;

const SPACE = 1;
const NAME_START = 2;
const NAME = 4;
const CLASS = new Uint8Array(256);
for (const byte of [0x20, 0x09, 0x0a, 0x0d]) CLASS[byte] = SPACE;
for (let byte = 0; byte < 256; byte++) {
  const letter = (byte >= 0x41 && byte <= 0x5a) || (byte >= 0x61 && byte <= 0x7a);
  if (letter || byte === 0x5f) CLASS[byte] = NAME_START | NAME;
  else if ((byte >= 0x30 && byte <= 0x39) || byte === 0x2d || byte === 0x2e || byte === COLON)
    CLASS[byte] = NAME;
}

const PREDEFINED: Record<string, string> = { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" };

const damaged = (): InvalidFileError =>
  new InvalidFileError('damaged', 'The file is damaged: a part of it is not well-formed XML.');

const documentType = (): InvalidFileError =>
  new InvalidFileError(
    'unsafe',
    'The file contains XML with a document type declaration. Office never writes one, and one can make an XML reader expand text without end.',
  );

const strayInside = (): InvalidFileError =>
  new InvalidFileError(
    'unsafe',
    'The file holds markup inside a value the engine counts (an element, a comment or a character reference), where Office never writes one.',
  );

interface Frame {
  local: string;
  mode: TextMode;
  units: number;
  pieces: string[];
  /** where text went before this element opened */
  outer: Frame | undefined;
}

/** Watched names by length and first byte, so a tag's name is matched without making a string of it. */
function watchTable(names: ReadonlySet<string>): (string[] | undefined)[] {
  const table: (string[] | undefined)[] = [];
  for (const local of names) {
    if (local.length > MAX_WATCHED_NAME) throw new RangeError(`Cannot watch ${local}`);
    const key = (local.length << 8) | local.charCodeAt(0);
    table[key] = [...(table[key] ?? []), local];
  }
  return table;
}

const SLOTS = 512;
/** Up to this many attributes, a repeat is found by comparing names; past it, by hashing them. */
const PAIRWISE = 16;
/** Text between tags is usually short: look this far ahead before asking for a search. */
const NEAR = 16;

class Scan implements XmlAttributes {
  private elements = 0;
  private depth = 0;
  private seenRoot = false;
  private rootClosed = false;
  private readonly openStart: Int32Array;
  private readonly openEnd: Int32Array;
  /** the frame of each open element the handler watches */
  private readonly openFrame: (Frame | undefined)[] = [];
  private textFrame: Frame | undefined;
  private readonly table: (string[] | undefined)[] | undefined;
  /** the next `<` and `&` at or after where they were last looked for; -1 when there is none */
  private nextLt = -2;
  private nextAmp = -2;
  /** name start, name end, value start, value end of each attribute of the tag being read */
  private readonly attributeAt = new Int32Array(MAX_ATTRIBUTES * 4);
  private attributeCount = 0;
  /** an open-addressing table of the current tag's attribute names, to refuse a repeat */
  private readonly slotHash = new Uint32Array(SLOTS);
  private readonly slotTag = new Int32Array(SLOTS).fill(-1);
  private readonly slotAttribute = new Int32Array(SLOTS);

  constructor(
    private readonly bytes: Buffer,
    private readonly handler: XmlHandler | undefined,
    private readonly maxDepth: number,
  ) {
    // a depth limit that is not a number is refused, as `checkLimit` refuses any such limit
    if (typeof maxDepth !== 'number' || Number.isNaN(maxDepth))
      throw new EngineLimitError('depth', maxDepth, 0);
    const capacity = Math.min(Math.max(1, maxDepth), 1 << 20) + 1;
    this.openStart = new Int32Array(capacity);
    this.openEnd = new Int32Array(capacity);
    this.table = handler?.names ? watchTable(handler.names) : undefined;
    this.other = handler?.other?.bind(handler);
  }

  private readonly other: ((kind: OtherMarkup, units: number) => void) | undefined;
  /** where the part's content starts, after any byte order mark */
  private start = 0;

  run(): number {
    const b = this.bytes;
    if ((b[0] === 0xff && b[1] === 0xfe) || (b[0] === 0xfe && b[1] === 0xff))
      throw new InvalidFileError(
        'unsupported',
        'A part of the file is XML in UTF-16. Office writes UTF-8, the only encoding the engine reads.',
      );
    if (!isUtf8(b)) throw damaged();
    let at = b[0] === 0xef && b[1] === 0xbb && b[2] === 0xbf ? 3 : 0;
    this.start = at;
    while (at < b.length) {
      const lt = this.ltFrom(at);
      const end = lt < 0 ? b.length : lt;
      if (end > at) {
        this.characters(at, end);
        if (this.depth > 0) this.other?.('text', decodedUnits(b, at, end));
      }
      if (lt < 0) break;
      at = forward(this.markup(lt), lt, 'the XML scan');
    }
    if (this.depth > 0 || !this.seenRoot) throw damaged();
    return this.elements;
  }

  // The scan only moves forward, so a search's result stays good until the scan passes it.
  // A few bytes are looked at first, so each step reads at most NEAR bytes twice.
  private ltFrom(from: number): number {
    const b = this.bytes;
    const near = Math.min(from + NEAR, b.length);
    for (let i = from; i < near; i++) if (b[i] === LT) return i;
    if (this.nextLt === -1 || this.nextLt >= near) return this.nextLt;
    this.nextLt = b.indexOf(LT, near);
    return this.nextLt;
  }

  private ampFrom(from: number): number {
    if (this.nextAmp === -1 || this.nextAmp >= from) return this.nextAmp;
    this.nextAmp = this.bytes.indexOf(AMP, from);
    return this.nextAmp;
  }

  private characters(from: number, to: number): void {
    const b = this.bytes;
    if (this.depth === 0) {
      for (let i = from; i < to; i++) if (!(CLASS[b[i]] & SPACE)) throw damaged();
      return;
    }
    const frame = this.textFrame;
    let at = from;
    for (let amp = this.ampFrom(at); amp >= 0 && amp < to; amp = this.ampFrom(at)) {
      if (frame) this.take(frame, at, amp);
      at = forward(this.reference(amp, to, frame), amp, 'the XML scan of a reference');
    }
    if (frame) this.take(frame, at, to);
  }

  /** Text without references, into the frame that wants it. */
  private take(frame: Frame, from: number, to: number): void {
    if (from >= to) return;
    if (collects(frame)) frame.pieces.push(this.bytes.toString('utf8', from, to));
    else if (frame.mode === 'count') frame.units += unitsOf(this.bytes, from, to);
  }

  /** The reference starting at `amp`, checked, and decoded into `frame`; returns where it ends. */
  private reference(amp: number, limit: number, frame: Frame | undefined): number {
    const b = this.bytes;
    const stop = Math.min(limit, amp + MAX_REFERENCE);
    let end = amp + 1;
    while (end < stop && b[end] !== SEMICOLON) end++;
    if (end >= stop || end === amp + 1) throw damaged();
    let decoded: string;
    if (b[amp + 1] === HASH) {
      const hex = b[amp + 2] === LOWER_X;
      const digits = b.toString('latin1', amp + (hex ? 3 : 2), end);
      if (!(hex ? /^[0-9A-Fa-f]+$/ : /^[0-9]+$/).test(digits)) throw damaged();
      const point = parseInt(digits, hex ? 16 : 10);
      if (!isXmlCharacter(point)) throw damaged();
      if (frame?.mode === 'collect-plain') throw strayInside();
      decoded = String.fromCodePoint(point);
    } else {
      const known = PREDEFINED[b.toString('latin1', amp + 1, end)];
      if (known === undefined) throw damaged();
      decoded = known;
    }
    if (frame && collects(frame)) frame.pieces.push(decoded);
    else if (frame?.mode === 'count') frame.units += decoded.length;
    return end + 1;
  }

  private markup(lt: number): number {
    const b = this.bytes;
    const next = b[lt + 1];
    if (next === SLASH) return this.endTag(lt);
    if (next === QUESTION) {
      // a processing instruction, such as the XML declaration
      const end = b.indexOf('?>', lt + 2, 'latin1');
      if (end < 0) throw damaged();
      if (this.textFrame && collects(this.textFrame)) throw strayInside();
      const declaration =
        lt === this.start &&
        b.toString('latin1', lt + 2, lt + 5) === 'xml' &&
        (CLASS[b[lt + 5]] & SPACE) !== 0;
      if (!declaration) this.other?.('instruction', 0);
      return end + 2;
    }
    if (next !== BANG) return this.startTag(lt);
    if (b[lt + 2] === 0x2d && b[lt + 3] === 0x2d) {
      const end = b.indexOf('-->', lt + 4, 'latin1');
      if (end < 0) throw damaged();
      if (this.textFrame && collects(this.textFrame)) throw strayInside();
      this.other?.('comment', 0);
      return end + 3;
    }
    if (b.toString('latin1', lt + 2, lt + 9) === '[CDATA[') {
      if (this.depth === 0) throw damaged();
      const end = b.indexOf(']]>', lt + 9, 'latin1');
      if (end < 0) throw damaged();
      const frame = this.textFrame;
      if (frame && collects(frame)) throw strayInside();
      if (frame?.mode === 'count') frame.units += unitsOf(b, lt + 9, end);
      this.other?.('cdata', 0);
      return end + 3;
    }
    // <!DOCTYPE, <!doctype, <!ENTITY or anything else that declares
    throw documentType();
  }

  /** Where the name starting at `from` ends; `localStart` is set to where its local part starts. */
  private localStart = 0;
  private name(from: number): number {
    const b = this.bytes;
    if (!(CLASS[b[from]] & NAME_START)) throw damaged();
    let local = from;
    let i = from + 1;
    while (CLASS[b[i]] & NAME) {
      if (b[i] === COLON) local = i + 1;
      i++;
    }
    if (local === i) throw damaged();
    this.localStart = local;
    return i;
  }

  private startTag(lt: number): number {
    const b = this.bytes;
    if (this.rootClosed) throw damaged();
    if (this.textFrame && collects(this.textFrame)) throw strayInside();
    const nameEnd = this.name(lt + 1);
    const local = this.localStart;
    this.elements++;
    this.seenRoot = true;
    // written so that a limit that is not a number refuses; the constructor has refused one already
    if (!(this.depth + 1 <= this.maxDepth) || this.depth >= this.openStart.length)
      throw new EngineLimitError('depth', this.maxDepth, this.depth + 1);
    let i = nameEnd;
    let empty = false;
    this.attributeCount = 0;
    for (;;) {
      const spaced = CLASS[b[i]] & SPACE;
      while (CLASS[b[i]] & SPACE) i++;
      if (b[i] === GT) {
        i++;
        break;
      }
      if (b[i] === SLASH && b[i + 1] === GT) {
        i += 2;
        empty = true;
        break;
      }
      if (!spaced) throw damaged();
      i = this.attribute(i, lt);
    }
    const watched = this.watched(local, nameEnd);
    let frame: Frame | undefined;
    if (watched !== undefined) {
      this.tagNameStart = lt + 1;
      this.tagNameEnd = nameEnd;
      this.tagEndAt = i;
      this.emptyTag = empty;
      const mode = this.handler?.open(watched, this);
      if (mode !== undefined) {
        frame = { local: watched, mode, units: 0, pieces: [], outer: this.textFrame };
        if (mode !== 'ignore') this.textFrame = frame;
      }
    }
    if (empty) {
      if (frame) this.closeFrame(frame, i, i);
      if (this.depth === 0) this.rootClosed = true;
      return i;
    }
    this.openStart[this.depth] = lt + 1;
    this.openEnd[this.depth] = nameEnd;
    this.openFrame[this.depth] = frame;
    this.depth++;
    return i;
  }

  /** One attribute starting at `from`, in the tag starting at `tag`; returns where it ends. */
  private attribute(from: number, tag: number): number {
    const b = this.bytes;
    const nameEnd = this.name(from);
    let i = nameEnd;
    while (CLASS[b[i]] & SPACE) i++;
    if (b[i] !== EQUALS) throw damaged();
    i++;
    while (CLASS[b[i]] & SPACE) i++;
    const quote = b[i];
    if (quote !== DOUBLE_QUOTE && quote !== SINGLE_QUOTE) throw damaged();
    const valueStart = ++i;
    // one pass to the closing quote: `<` is not allowed in a value; `>` is, though Office escapes it
    for (;;) {
      const byte = b[i];
      if (byte === quote) break;
      if (byte === LT || byte === undefined) throw damaged();
      if (byte === AMP) i = this.reference(i, b.length, undefined);
      else i++;
    }
    if (this.attributeCount >= MAX_ATTRIBUTES)
      throw new InvalidFileError(
        'unsafe',
        `An element in the file has more than ${MAX_ATTRIBUTES} attributes, where no Office element has more than a few dozen.`,
      );
    this.refuseRepeat(from, nameEnd, tag);
    const at = this.attributeCount * 4;
    this.attributeAt[at] = from;
    this.attributeAt[at + 1] = nameEnd;
    this.attributeAt[at + 2] = valueStart;
    this.attributeAt[at + 3] = i;
    this.attributeCount++;
    return i + 1;
  }

  /**
   * Refuse an attribute named twice in one tag, in time linear in the number
   * of attributes: the first few are compared with each other, the rest
   * looked up in a hash table of the names before them.
   */
  private refuseRepeat(from: number, to: number, tag: number): void {
    const count = this.attributeCount;
    if (count < PAIRWISE) {
      for (let k = 0; k < count; k++)
        if (this.sameBytes(from, to, this.attributeAt[k * 4], this.attributeAt[k * 4 + 1]))
          throw damaged();
      return;
    }
    if (count === PAIRWISE)
      for (let k = 0; k < count; k++)
        this.hashName(this.attributeAt[k * 4], this.attributeAt[k * 4 + 1], tag, k);
    this.hashName(from, to, tag, count);
  }

  /** Put a name into the hash table of the tag starting at `tag`, refusing one already there. */
  private hashName(from: number, to: number, tag: number, index: number): void {
    const b = this.bytes;
    let hash = 0x811c9dc5;
    for (let i = from; i < to; i++) hash = Math.imul(hash ^ b[i], 0x01000193);
    hash >>>= 0;
    let slot = hash & (SLOTS - 1);
    while (this.slotTag[slot] === tag) {
      if (this.slotHash[slot] === hash) {
        const other = this.slotAttribute[slot] * 4;
        if (this.sameBytes(from, to, this.attributeAt[other], this.attributeAt[other + 1]))
          throw damaged();
      }
      slot = (slot + 1) & (SLOTS - 1);
    }
    this.slotTag[slot] = tag;
    this.slotHash[slot] = hash;
    this.slotAttribute[slot] = index;
  }

  /** Whether two runs of the part's bytes are the same; names are short, so a loop beats a native call. */
  private sameBytes(from: number, to: number, otherFrom: number, otherTo: number): boolean {
    if (to - from !== otherTo - otherFrom) return false;
    const b = this.bytes;
    for (let i = 0; i < to - from; i++) if (b[from + i] !== b[otherFrom + i]) return false;
    return true;
  }

  /** The watched local name this element has, if the handler watches it. */
  private watched(local: number, end: number): string | undefined {
    if (!this.handler) return undefined;
    const b = this.bytes;
    if (!this.table) return b.toString('latin1', local, end);
    const length = end - local;
    if (length > MAX_WATCHED_NAME) return undefined;
    const candidates = this.table[(length << 8) | b[local]];
    if (!candidates) return undefined;
    for (const candidate of candidates) if (this.nameIs(local, end, candidate)) return candidate;
    return undefined;
  }

  private nameIs(from: number, to: number, name: string): boolean {
    if (to - from !== name.length) return false;
    for (let i = 0; i < name.length; i++)
      if (this.bytes[from + i] !== name.charCodeAt(i)) return false;
    return true;
  }

  private tagNameStart = 0;
  private tagNameEnd = 0;

  qualifiedName(): string {
    return this.bytes.toString('latin1', this.tagNameStart, this.tagNameEnd);
  }

  count(): number {
    return this.attributeCount;
  }

  private tagEndAt = 0;
  private emptyTag = false;

  tagStart(): number {
    return this.tagNameStart - 1;
  }

  nameEnd(): number {
    return this.tagNameEnd;
  }

  tagEnd(): number {
    return this.tagEndAt;
  }

  isEmpty(): boolean {
    return this.emptyTag;
  }

  level(): number {
    return this.depth + 1;
  }

  longest(): number {
    let longest = 0;
    for (let at = 0; at < this.attributeCount * 4; at += 4) {
      const units = decodedUnits(this.bytes, this.attributeAt[at + 2], this.attributeAt[at + 3]);
      if (units > longest) longest = units;
    }
    return longest;
  }

  private valueRange(name: string): number {
    for (let at = 0; at < this.attributeCount * 4; at += 4)
      if (this.nameIs(this.attributeAt[at], this.attributeAt[at + 1], name)) return at;
    return -1;
  }

  raw(name: string): string | undefined {
    const at = this.valueRange(name);
    if (at < 0) return undefined;
    return this.bytes.toString('latin1', this.attributeAt[at + 2], this.attributeAt[at + 3]);
  }

  text(name: string): string | undefined {
    const at = this.valueRange(name);
    if (at < 0) return undefined;
    return decodedText(this.bytes, this.attributeAt[at + 2], this.attributeAt[at + 3]);
  }

  private endTag(lt: number): number {
    const b = this.bytes;
    const nameEnd = this.name(lt + 2);
    let i = nameEnd;
    while (CLASS[b[i]] & SPACE) i++;
    if (b[i] !== GT || this.depth === 0) throw damaged();
    const top = this.depth - 1;
    if (!this.sameBytes(lt + 2, nameEnd, this.openStart[top], this.openEnd[top])) throw damaged();
    this.depth = top;
    const frame = this.openFrame[top];
    this.openFrame[top] = undefined;
    if (frame) this.closeFrame(frame, lt, i + 1);
    if (this.depth === 0) this.rootClosed = true;
    return i + 1;
  }

  private closeFrame(frame: Frame, closeStart: number, end: number): void {
    if (frame.mode !== 'ignore') this.textFrame = frame.outer;
    // a counted element's text also counts for the counted element around it
    if (frame.mode === 'count' && this.textFrame?.mode === 'count')
      this.textFrame.units += frame.units;
    let text: number | string | undefined;
    if (frame.mode === 'count') text = frame.units;
    else if (collects(frame)) text = frame.pieces.join('');
    this.handler?.close?.(frame.local, text, closeStart, end);
  }
}

function collects(frame: Frame): boolean {
  return frame.mode === 'collect' || frame.mode === 'collect-plain';
}

function isXmlCharacter(point: number): boolean {
  if (point === 0x9 || point === 0xa || point === 0xd) return true;
  if (point < 0x20 || point > MAX_CODE_POINT) return false;
  return !(point >= 0xd800 && point <= 0xdfff) && point !== 0xfffe && point !== 0xffff;
}

/** UTF-16 code units in valid UTF-8: one per character, two beyond the first plane. */
function unitsOf(bytes: Uint8Array, from: number, to: number): number {
  let units = 0;
  for (let i = from; i < to; i++) {
    const byte = bytes[i];
    if ((byte & 0xc0) !== 0x80) units += byte >= 0xf0 ? 2 : 1;
  }
  return units;
}

/** The length of a value whose references the scan has checked, decoded, in UTF-16 code units. */
function decodedUnits(bytes: Buffer, from: number, to: number): number {
  let units = 0;
  for (let i = from; i < to; i++) {
    const byte = bytes[i];
    if (byte === AMP) {
      // a checked reference is one character: two code units beyond the first plane
      let end = i + 1;
      while (bytes[end] !== SEMICOLON) end++;
      units += decodedText(bytes, i, end + 1).length;
      i = end;
    } else if ((byte & 0xc0) !== 0x80) units += byte >= 0xf0 ? 2 : 1;
  }
  return units;
}

/** A value whose references the scan has checked, decoded. */
function decodedText(bytes: Buffer, from: number, to: number): string {
  const raw = bytes.toString('utf8', from, to);
  if (!raw.includes('&')) return raw;
  return raw.replace(/&(#x[0-9A-Fa-f]+|#[0-9]+|lt|gt|amp|quot|apos);/g, (_, name: string) => {
    if (!name.startsWith('#')) return PREDEFINED[name];
    const hex = name[1] === 'x';
    return String.fromCodePoint(parseInt(name.slice(hex ? 2 : 1), hex ? 16 : 10));
  });
}

/**
 * Check a part and tell `handler` about the elements it watches. Returns how
 * many elements the part has. Throws `InvalidFileError` for anything that is
 * not plain XML, and `EngineLimitError` when elements nest deeper than
 * `maxDepth`, or when `maxDepth` is not a number.
 */
export function scanXml(bytes: Buffer, handler: XmlHandler | undefined, maxDepth: number): number {
  return new Scan(bytes, handler, maxDepth).run();
}
