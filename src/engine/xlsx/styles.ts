/**
 * Copy cell styles from the draft's package into Main's package.
 *
 * A cell's look is an index into styles.xml (<cellXfs>), and each xf points at
 * a font, fill, border and number format. When the draft's styles.xml differs
 * from Main's (it usually does: the draft was saved by someone else), the
 * draft's index means nothing in Main's file. This finds or appends the same
 * font, fill, border, number format and xf in Main's styles.xml and returns
 * the index there, so a formatting change from the draft survives a merge.
 */
import { attributesOf } from '../common/xml';

/** Number formats below this id are built in and mean the same in every file. */
const FIRST_CUSTOM_NUMFMT_ID = 164;

type SectionName = 'numFmts' | 'fonts' | 'fills' | 'borders' | 'cellXfs';
type IndexedSection = 'fonts' | 'fills' | 'borders';

/** One list in styles.xml (e.g. <fonts>) and its items as XML text. */
interface Section {
  name: string;
  element: string;
  items: string[];
}

type Sections = Record<SectionName, Section>;

/** Set one attribute in a start tag, adding it after the element name when it is missing. */
function setTagAttribute(tag: string, name: string, value: string): string {
  const pattern = new RegExp(`(\\s)${name}\\s*=\\s*"[^"]*"`);
  if (pattern.test(tag)) return tag.replace(pattern, `$1${name}="${value}"`);
  return tag.replace(/^<(\w+)/, `<$1 ${name}="${value}"`);
}

/** A list and its items; null when styles.xml does not have it. */
function readSection(xml: string, name: string, element: string): Section | null {
  const match = new RegExp(`<${name}\\b[^>]*?(?:/>|>([\\s\\S]*?)</${name}>)`).exec(xml);
  if (!match) return null;
  const inner = match[1] ?? '';
  const itemPattern = new RegExp(
    `<${element}\\b[^>]*?/>|<${element}\\b[^>]*?>[\\s\\S]*?</${element}>`,
    'g',
  );
  return { name, element, items: [...inner.matchAll(itemPattern)].map((item) => item[0]) };
}

function writeSection(xml: string, section: Section): string {
  const { name, items } = section;
  const body = `<${name} count="${items.length}">${items.join('')}</${name}>`;
  const existing = new RegExp(`<${name}\\b[^>]*?(?:/>|>[\\s\\S]*?</${name}>)`);
  if (existing.test(xml)) return xml.replace(existing, () => body);
  // numFmts must be the first child of styleSheet
  return xml.replace(/(<styleSheet\b[^>]*>)/, (_match, open: string) => open + body);
}

/** A list that may be missing, as an empty one. */
function readList(xml: string, name: SectionName, element: string): Section {
  return readSection(xml, name, element) ?? { name, element, items: [] };
}

function readSections(xml: string): Sections {
  return {
    numFmts: readList(xml, 'numFmts', 'numFmt'),
    fonts: readList(xml, 'fonts', 'font'),
    fills: readList(xml, 'fills', 'fill'),
    borders: readList(xml, 'borders', 'border'),
    cellXfs: readList(xml, 'cellXfs', 'xf'),
  };
}

export class StyleImporter {
  /** Main's style lists, appended to as styles are imported */
  private readonly target: Sections;
  /** the draft's style lists */
  private readonly source: Sections;
  /** number of cell style xfs in Main: an xf's xfId must stay below it */
  private readonly cellStyleXfs: number;
  private readonly imported = new Map<string, string | undefined>();
  /** whether anything was added to Main's styles */
  changed = false;

  constructor(
    private readonly targetXml: string,
    sourceXml: string,
  ) {
    this.target = readSections(targetXml);
    this.source = readSections(sourceXml);
    // a file without the list has the one implied Normal style
    this.cellStyleXfs = readSection(targetXml, 'cellStyleXfs', 'xf')?.items.length ?? 1;
  }

  private findOrAdd(section: IndexedSection | 'cellXfs', item: string): number {
    const items = this.target[section].items;
    const index = items.indexOf(item);
    if (index >= 0) return index;
    items.push(item);
    this.changed = true;
    return items.length - 1;
  }

  /** Main's id for the draft's number format `id`, adding the format to Main when it is new. */
  private numFmt(id: string | undefined): string {
    const numFmtId = Number(id ?? 0);
    if (numFmtId < FIRST_CUSTOM_NUMFMT_ID) return String(numFmtId);
    const source = this.source.numFmts.items
      .map((item) => attributesOf(item))
      .find((attributes) => Number(attributes.numFmtId) === numFmtId);
    if (!source) return '0';
    const existing = this.target.numFmts.items
      .map((item) => attributesOf(item))
      .find((attributes) => attributes.formatCode === source.formatCode);
    if (existing) return existing.numFmtId;
    const usedIds = this.target.numFmts.items.map(
      (item) => Number(attributesOf(item).numFmtId) || 0,
    );
    const next = Math.max(FIRST_CUSTOM_NUMFMT_ID - 1, ...usedIds) + 1;
    this.target.numFmts.items.push(
      `<numFmt numFmtId="${next}" formatCode="${source.formatCode}"/>`,
    );
    this.changed = true;
    return String(next);
  }

  /** Index in Main's cellXfs equivalent to the draft's style index `s` (undefined if the draft has no such style). */
  importXf(s: string | undefined): string | undefined {
    const key = s ?? '0';
    if (this.imported.has(key)) return this.imported.get(key);
    const xf = this.source.cellXfs.items[Number(key)];
    const open = xf ? /^<xf\b[^>]*?\/?>/.exec(xf)?.[0] : undefined;
    if (!xf || !open) {
      this.imported.set(key, undefined);
      return undefined;
    }
    const attributes = attributesOf(open);
    let tag = open;
    const remap = (section: IndexedSection, attribute: string): void => {
      if (attributes[attribute] === undefined) return;
      const item = this.source[section].items[Number(attributes[attribute])];
      if (item !== undefined)
        tag = setTagAttribute(tag, attribute, String(this.findOrAdd(section, item)));
    };
    remap('fonts', 'fontId');
    remap('fills', 'fillId');
    remap('borders', 'borderId');
    if (attributes.numFmtId !== undefined)
      tag = setTagAttribute(tag, 'numFmtId', this.numFmt(attributes.numFmtId));
    // a named cell style Main does not have: fall back to Normal
    if (attributes.xfId !== undefined && Number(attributes.xfId) >= this.cellStyleXfs)
      tag = setTagAttribute(tag, 'xfId', '0');
    const index = String(this.findOrAdd('cellXfs', tag + xf.slice(open.length)));
    this.imported.set(key, index);
    return index;
  }

  /** Main's styles.xml with the imported styles added. */
  xml(): string {
    let xml = this.targetXml;
    for (const name of ['numFmts', 'fonts', 'fills', 'borders', 'cellXfs'] as const) {
      if (name === 'numFmts' && !this.target.numFmts.items.length) continue;
      xml = writeSection(xml, this.target[name]);
    }
    return xml;
  }
}
