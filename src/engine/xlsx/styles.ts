/**
 * Copy cell styles from the draft's package into Main's package.
 *
 * A cell's look is an index into styles.xml (<cellXfs>), and each xf points at
 * a font, fill, border and number format. When the draft's styles.xml differs
 * from Main's (it usually does: the draft was saved by someone else), the
 * draft's index means nothing in Main's file. This finds or appends the same
 * font, fill, border, number format and xf in Main's styles.xml and returns
 * the index there, so a formatting change from the draft survives a merge.
 *
 * Both parts are read through the engine's scanner (`XmlText`), never by
 * pattern, and every lookup is through a map, so importing costs time in
 * proportion to the styles read and imported.
 */
import { DEFAULT_LIMITS } from '../common/limits';
import { escapeXml, setAttribute } from '../common/xml';
import { XmlText, type Splice, type XmlElement } from '../common/xml-edit';

/** Number formats below this id are built in and mean the same in every file. */
const FIRST_CUSTOM_NUMFMT_ID = 164;

/** The lists of styles.xml this reads, in the order the schema puts them. */
const SECTIONS = [
  ['numFmts', 'numFmt'],
  ['fonts', 'font'],
  ['fills', 'fill'],
  ['borders', 'border'],
  ['cellStyleXfs', 'xf'],
  ['cellXfs', 'xf'],
  ['cellStyles', 'cellStyle'],
] as const;

/** Every child <styleSheet> may have, in schema order: a missing list goes before the first one present after it. */
const SCHEMA_ORDER = [
  'numFmts',
  'fonts',
  'fills',
  'borders',
  'cellStyleXfs',
  'cellXfs',
  'cellStyles',
  'dxfs',
  'tableStyles',
  'colors',
  'extLst',
];

type SectionName = (typeof SECTIONS)[number][0];
type IndexedSection = 'fonts' | 'fills' | 'borders';

/** One list in styles.xml (e.g. <fonts>): its items as XML text, and where each is. */
class Section {
  readonly items: string[] = [];
  private readonly index = new Map<string, number>();

  constructor(
    readonly name: SectionName,
    readonly element: XmlElement | undefined,
    items: string[],
  ) {
    for (const item of items) this.push(item);
  }

  push(item: string): number {
    this.items.push(item);
    const at = this.items.length - 1;
    if (!this.index.has(item)) this.index.set(item, at);
    return at;
  }

  indexOf(item: string): number {
    return this.index.get(item) ?? -1;
  }

  /** Puts `item` at `at` in place of what was there. */
  replace(at: number, item: string): void {
    const old = this.items[at];
    if (old !== undefined && this.index.get(old) === at) this.index.delete(old);
    this.items[at] = item;
    if (!this.index.has(item)) this.index.set(item, at);
  }
}

/** A styles part read once by the scanner. */
class StylesText {
  readonly part: XmlText;
  readonly root: XmlElement | undefined;

  constructor(xml: string, maxDepth: number) {
    this.part = new XmlText(
      xml,
      ['styleSheet', ...SCHEMA_ORDER, ...new Set(SECTIONS.map(([, item]) => item))],
      maxDepth,
    );
    const root = this.part.root();
    this.root = root?.name === 'styleSheet' ? root : undefined;
  }

  child(name: string): XmlElement | undefined {
    return this.root && this.part.childOf(this.root, name);
  }

  /** A list and its items as written; empty when styles.xml does not have it. */
  section(name: SectionName, item: string): Section {
    const element = this.child(name);
    const items = element ? this.part.childrenOf(element, item) : [];
    return new Section(
      name,
      element,
      items.map((child) => this.part.outer(child)),
    );
  }
}

type Sections = Record<SectionName, Section>;

/** An item read from styles text: its attributes, decoded, and its text after the start tag's attributes. */
interface ParsedItem {
  attributes: Record<string, string>;
  attrText: string;
  tail: string;
}

/** The parts of one item as written, read by the scanner (items are small). */
function parseItem(item: string, name: string): ParsedItem | null {
  const part = new XmlText(item, [name], DEFAULT_LIMITS.depth);
  const element = part.root();
  if (!element) return null;
  return {
    attributes: part.attributes(element),
    attrText: part.attributeText(element),
    // from the tag's `>` or `/>` to the end of the element
    tail: part.slice(element.openEnd - (element.empty ? 2 : 1), element.end),
  };
}

export class StyleImporter {
  private readonly targetText: StylesText;
  /** Main's style lists, appended to as styles are imported */
  private readonly target: Sections;
  /** the draft's style lists */
  private readonly source: Sections;
  /** the draft's named cell styles by their xf (xfId), as written */
  private readonly sourceNamed = new Map<string, ParsedItem>();
  /** Main's named cell styles' xfs, by name (lower case) and by built-in id */
  private readonly targetByName = new Map<string, string>();
  private readonly targetByBuiltin = new Map<string, string>();
  /** Main's xfId for each of the draft's, as found or brought in */
  private readonly importedNamed = new Map<string, string>();
  private readonly imported = new Map<string, string | undefined>();
  /** the draft's custom number formats by id */
  private readonly sourceFormats = new Map<number, string>();
  /** Main's custom number formats: id by format code, and the highest id */
  private readonly targetFormats = new Map<string, string>();
  private lastFormatId = FIRST_CUSTOM_NUMFMT_ID - 1;
  /** whether anything was added to Main's styles */
  changed = false;

  constructor(targetXml: string, sourceXml: string, maxDepth = DEFAULT_LIMITS.depth) {
    this.targetText = new StylesText(targetXml, maxDepth);
    const sourceText = new StylesText(sourceXml, maxDepth);
    this.target = readSections(this.targetText);
    this.source = readSections(sourceText);
    for (const item of this.source.cellStyles.items) {
      const parsed = parseItem(item, 'cellStyle');
      const xfId = parsed?.attributes.xfId;
      if (parsed && xfId !== undefined && !this.sourceNamed.has(xfId))
        this.sourceNamed.set(xfId, parsed);
    }
    for (const item of this.target.cellStyles.items) this.noteTargetNamed(item);
    for (const item of this.source.numFmts.items) {
      const attributes = parseItem(item, 'numFmt')?.attributes;
      const id = Number(attributes?.numFmtId);
      if (attributes?.formatCode !== undefined && Number.isInteger(id))
        this.sourceFormats.set(id, attributes.formatCode);
    }
    for (const item of this.target.numFmts.items) {
      const attributes = parseItem(item, 'numFmt')?.attributes;
      if (!attributes || attributes.numFmtId === undefined) continue;
      if (attributes.formatCode !== undefined && !this.targetFormats.has(attributes.formatCode))
        this.targetFormats.set(attributes.formatCode, attributes.numFmtId);
      const id = Number(attributes.numFmtId);
      if (Number.isInteger(id) && id > this.lastFormatId) this.lastFormatId = id;
    }
  }

  private findOrAdd(section: IndexedSection | 'cellXfs', item: string): number {
    const index = this.target[section].indexOf(item);
    if (index >= 0) return index;
    this.changed = true;
    return this.target[section].push(item);
  }

  /** Main's id for the draft's number format `id`, adding the format to Main when it is new. */
  private numFmt(id: string | undefined): string {
    const numFmtId = Number(id ?? 0);
    if (!(numFmtId >= FIRST_CUSTOM_NUMFMT_ID)) return String(numFmtId || 0);
    const formatCode = this.sourceFormats.get(numFmtId);
    if (formatCode === undefined) return '0';
    return this.formatId(formatCode);
  }

  /** Main's id for a custom number format, adding the format to Main when it is new. */
  private formatId(formatCode: string): string {
    const existing = this.targetFormats.get(formatCode);
    if (existing !== undefined) return existing;
    const next = String(++this.lastFormatId);
    this.target.numFmts.push(`<numFmt numFmtId="${next}" formatCode="${escapeXml(formatCode)}"/>`);
    this.targetFormats.set(formatCode, next);
    this.changed = true;
    return next;
  }

  private noteTargetNamed(item: string): void {
    const attributes = parseItem(item, 'cellStyle')?.attributes;
    if (!attributes || attributes.xfId === undefined) return;
    const name = attributes.name?.toLowerCase();
    if (name !== undefined && !this.targetByName.has(name))
      this.targetByName.set(name, attributes.xfId);
    if (attributes.builtinId !== undefined && !this.targetByBuiltin.has(attributes.builtinId))
      this.targetByBuiltin.set(attributes.builtinId, attributes.xfId);
  }

  /**
   * Main's xfId for the draft's: the named cell style of the same name (or
   * built-in id) in Main, or the draft's brought into Main's lists when Main
   * has none; Normal (0) for the draft's Normal or an xf no style names.
   */
  private namedStyle(xfId: string): string {
    if (xfId === '0') return '0';
    const known = this.importedNamed.get(xfId);
    if (known !== undefined) return known;
    const named = this.sourceNamed.get(xfId);
    const name = named?.attributes.name?.toLowerCase();
    const builtin = named?.attributes.builtinId;
    let found =
      (name !== undefined ? this.targetByName.get(name) : undefined) ??
      (builtin !== undefined ? this.targetByBuiltin.get(builtin) : undefined);
    if (found === undefined && named) {
      const xf = this.remappedXf(this.source.cellStyleXfs.items[Number(xfId)], false);
      if (xf !== undefined) {
        // a file without the list has the one implied Normal style: written out first
        if (!this.target.cellStyleXfs.items.length)
          this.target.cellStyleXfs.push('<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>');
        if (!this.target.cellStyles.items.length) {
          const normal = '<cellStyle name="Normal" xfId="0" builtinId="0"/>';
          this.target.cellStyles.push(normal);
          this.noteTargetNamed(normal);
        }
        found = String(this.target.cellStyleXfs.push(xf));
        const style = `<cellStyle${setAttribute(named.attrText, 'xfId', found)}${named.tail}`;
        this.target.cellStyles.push(style);
        this.noteTargetNamed(style);
        this.changed = true;
      }
    }
    const out = found ?? '0';
    this.importedNamed.set(xfId, out);
    return out;
  }

  /** Main's xfId for the draft's named cell style `xfId`, brought in by name when Main has none of that name. */
  importNamed(xfId: string): string {
    return this.namedStyle(xfId);
  }

  /** Index in Main's cellXfs equivalent to the draft's style index `s` (undefined if the draft has no such style). */
  importXf(s: string | undefined): string | undefined {
    const key = s ?? '0';
    if (this.imported.has(key)) return this.imported.get(key);
    const xf = this.remappedXf(this.source.cellXfs.items[Number(key)]);
    if (xf === undefined) {
      this.imported.set(key, undefined);
      return undefined;
    }
    const index = String(this.findOrAdd('cellXfs', xf));
    this.imported.set(key, index);
    return index;
  }

  /**
   * Main's default format (its format 0) made the draft's: the format of
   * every cell without one of its own (round 11). The draft's cells without a
   * format then have Main's 0. The named styles are a block of their own,
   * merged with the parts beyond the cells (unmodelled.ts).
   */
  importDefault(): void {
    const xf = this.remappedXf(this.source.cellXfs.items[0]);
    if (xf === undefined) return;
    this.target.cellXfs.replace(0, xf);
    this.imported.set('0', '0');
    this.changed = true;
  }

  /**
   * A draft xf as Main's file says it: its font, fill, border and number
   * format by Main's numbers, and the named cell style it is based on (a
   * cell's xf, not a named style's own).
   */
  private remappedXf(xf: string | undefined, cellXf = true): string | undefined {
    const parsed = xf === undefined ? null : parseItem(xf, 'xf');
    if (!parsed) return undefined;
    const { attributes } = parsed;
    let attrText = parsed.attrText;
    const remap = (section: IndexedSection, attribute: string): void => {
      if (attributes[attribute] === undefined) return;
      const item = this.source[section].items[Number(attributes[attribute])];
      if (item !== undefined)
        attrText = setAttribute(attrText, attribute, String(this.findOrAdd(section, item)));
    };
    remap('fonts', 'fontId');
    remap('fills', 'fillId');
    remap('borders', 'borderId');
    if (attributes.numFmtId !== undefined)
      attrText = setAttribute(attrText, 'numFmtId', this.numFmt(attributes.numFmtId));
    // the named cell style it is based on, as Main's file numbers it (eleventh review, minor)
    if (cellXf && attributes.xfId !== undefined)
      attrText = setAttribute(attrText, 'xfId', this.namedStyle(attributes.xfId));
    return `<xf${attrText}${parsed.tail}`;
  }

  /**
   * Index in Main's cellXfs of Main's own style `s` with the custom number
   * format `formatCode` in place of its own (added when new); undefined when
   * Main has no such style.
   */
  withNumberFormat(s: string | undefined, formatCode: string): string | undefined {
    const xf = this.target.cellXfs.items[Number(s ?? '0')];
    const parsed = xf === undefined ? null : parseItem(xf, 'xf');
    if (!parsed) return undefined;
    let attrText = setAttribute(parsed.attrText, 'numFmtId', this.formatId(formatCode));
    attrText = setAttribute(attrText, 'applyNumberFormat', '1');
    return String(this.findOrAdd('cellXfs', `<xf${attrText}${parsed.tail}`));
  }

  /** Main's styles.xml with the imported styles added. */
  xml(): string {
    const { part, root } = this.targetText;
    if (!root) throw new Error('Engine invariant broken: styles written without a styleSheet');
    const splices: Splice[] = [];
    for (const name of [
      'numFmts',
      'fonts',
      'fills',
      'borders',
      'cellStyleXfs',
      'cellXfs',
      'cellStyles',
    ] as const) {
      const section = this.target[name];
      if (!section.items.length) continue;
      const { element } = section;
      const attrText = setAttribute(
        element ? part.attributeText(element) : '',
        'count',
        String(section.items.length),
      );
      const text = `<${name}${attrText}>${section.items.join('')}</${name}>`;
      if (element) {
        splices.push({ from: element.start, to: element.end, text });
        continue;
      }
      // a list Main lacks goes where the schema puts it
      const after = SCHEMA_ORDER.slice(SCHEMA_ORDER.indexOf(name) + 1);
      const next = root.children.find(
        (child) => child.level === root.level + 1 && after.includes(child.name),
      );
      if (next) splices.push({ from: next.start, to: next.start, text });
      else splices.push(part.appendTo(root, text));
    }
    return part.spliced(splices);
  }
}

/**
 * A styles part's named cell styles, by name (lower case): each one's xfId,
 * and its definition (the style's attributes but its xfId, and its xf).
 */
function namedStyles(
  xml: string,
  maxDepth: number,
): Map<string, { xfId: string; definition: string }> {
  const sections = readSections(new StylesText(xml, maxDepth));
  const out = new Map<string, { xfId: string; definition: string }>();
  for (const item of sections.cellStyles.items) {
    const attributes = parseItem(item, 'cellStyle')?.attributes;
    const name = attributes?.name?.toLowerCase();
    if (!attributes || name === undefined || attributes.xfId === undefined || out.has(name))
      continue;
    const { xfId, ...rest } = attributes;
    const xf = sections.cellStyleXfs.items[Number(xfId)] ?? '';
    out.set(name, {
      xfId,
      definition: `${JSON.stringify(Object.entries(rest).toSorted())}\n${xf}`,
    });
  }
  return out;
}

/**
 * How one side changed the named cell styles from the starting point's:
 * 'same', 'added' (only new names, each of the starting point's as it was)
 * or 'changed'; with the names added, by their xfId on the side.
 */
export function namedStylesChange(
  baseXml: string,
  sideXml: string,
  maxDepth: number,
): { change: 'same' | 'added' | 'changed'; added: string[] } {
  const [base, side] = [namedStyles(baseXml, maxDepth), namedStyles(sideXml, maxDepth)];
  for (const [name, style] of base)
    if (side.get(name)?.definition !== style.definition) return { change: 'changed', added: [] };
  const added = [...side].flatMap(([name, style]) => (base.has(name) ? [] : [style.xfId]));
  return { change: added.length ? 'added' : 'same', added };
}

function readSections(styles: StylesText): Sections {
  const sections = {} as Sections;
  for (const [name, item] of SECTIONS) sections[name] = styles.section(name, item);
  return sections;
}
