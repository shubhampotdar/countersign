/**
 * A package's cell formats, each all it says (font, fill, border, number
 * format, alignment, protection, named style), by number: the form the
 * comparison (residue.ts) and the merge (cell-format.ts, unmodelled.ts)
 * compare a format in, as files number their styles differently.
 */
import type { Package } from '../common/archive';
import { canonicalXml } from '../common/canonical-xml';
import { attributesOf } from '../common/xml';

const STYLES_PART = 'xl/styles.xml';
const UTF8 = new TextDecoder();

function textOf(pkg: Package, name: string): string | undefined {
  const bytes = pkg.content(name);
  return bytes ? UTF8.decode(bytes).replace(/^\uFEFF/, '') : undefined;
}

/** The styles part's lists by number, for a style index read whole. */
export interface Styles {
  /** each cell format (cellXfs) as all it says: font, fill, border, number format, alignment, protection, named style */
  whole: string[];
  /** each cell format as what the model does not hold of it: protection, a leading apostrophe, the named style */
  beyond: string[];
  /** the differential formats (conditional formats, tables, table styles), canonical, by number */
  dxfs: string[];
}

/** A list's items as written (`raw`), or canonical. */
export function listOf(xml: string, list: string, item: string, raw = false): string[] {
  const body = new RegExp(
    `<(?:\\w+:)?${list}\\b[^>]*?(?:/>|>([\\s\\S]*?)</(?:\\w+:)?${list}>)`,
  ).exec(xml)?.[1];
  if (!body) return [];
  return [
    ...body.matchAll(
      new RegExp(`<(?:\\w+:)?${item}\\b[^>]*?(?:/>|>[\\s\\S]*?</(?:\\w+:)?${item}>)`, 'g'),
    ),
  ].map((match) => (raw ? match[0] : canonicalXml(match[0])));
}

export function stylesOf(pkg: Package): Styles {
  const xml = textOf(pkg, STYLES_PART) ?? '';
  // the cell formats' number formats are those of <numFmts> alone: a rule's differential
  // format (<dxf>) carries a <numFmt> of its own, often of the same number
  const formats = new Map(
    listOf(xml, 'numFmts', 'numFmt', true).map((numFmt) => {
      const match = /<[^>]*>/.exec(numFmt) ?? [''];
      const attributes = attributesOf(match[0]);
      return [attributes.numFmtId, attributes.formatCode ?? ''] as const;
    }),
  );
  const fonts = listOf(xml, 'fonts', 'font');
  const fills = listOf(xml, 'fills', 'fill');
  const borders = listOf(xml, 'borders', 'border');
  const named = new Map(
    [...xml.matchAll(/<(?:\w+:)?cellStyle\b[^>]*>/g)].map((match) => {
      const attributes = attributesOf(match[0]);
      return [attributes.xfId, attributes.name ?? ''] as const;
    }),
  );
  // as written: their attributes are read
  const xfs = listOf(xml, 'cellXfs', 'xf', true);
  const whole: string[] = [];
  const beyond: string[] = [];
  for (const xf of xfs) {
    const attributes = attributesOf(/<[^>]*>/.exec(xf)?.[0] ?? '');
    const protection = canonicalXml(/<(?:\w+:)?protection\b[^>]*\/?>/.exec(xf)?.[0] ?? '');
    const style = named.get(attributes.xfId ?? '0') ?? '';
    const beyondText = [
      protection,
      attributes.quotePrefix === '1' ? 'quotePrefix' : '',
      style && style !== 'Normal' ? `style=${style}` : '',
      attributes.pivotButton === '1' ? 'pivotButton' : '',
    ]
      .filter(Boolean)
      .join(' ');
    beyond.push(beyondText);
    const numFmt = attributes.numFmtId ?? '0';
    // all the format says: what it points at, as what that is, and the rest of it as written
    // (which parts Excel is told to apply are left out: it applies what the format says)
    const own = canonicalXml(
      xf.replace(/\s(fontId|fillId|borderId|numFmtId|xfId|apply\w+)\s*=\s*("[^"]*"|'[^']*')/g, ''),
    );
    whole.push(
      [
        fonts[Number(attributes.fontId ?? 0)] ?? '',
        fills[Number(attributes.fillId ?? 0)] ?? '',
        borders[Number(attributes.borderId ?? 0)] ?? '',
        `numFmt=${formats.get(numFmt) ?? numFmt}`,
        `base=${style || `#${attributes.xfId ?? 0}`}`,
        own,
      ].join('|'),
    );
  }
  return { whole, beyond, dxfs: listOf(xml, 'dxfs', 'dxf') };
}

const formatsRead = new WeakMap<Package, string[]>();

/** Each cell format (cellXfs) of a package, all it says, by number (read once per package). */
export function cellFormatsOf(pkg: Package): string[] {
  let whole = formatsRead.get(pkg);
  if (!whole) {
    whole = stylesOf(pkg).whole;
    formatsRead.set(pkg, whole);
  }
  return whole;
}
