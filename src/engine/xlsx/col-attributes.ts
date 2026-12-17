/**
 * A column's own settings, on its <col> element in <cols>: its style (an
 * index into the styles part), whether it is hidden, its outline (grouping)
 * level and whether its group is collapsed, whether its phonetic text shows,
 * its width. The unmodelled merge (unmodelled.ts) merges them three ways
 * column by column, as it does rows' (row-attributes.ts), the style as the
 * format it is (styles are numbered differently in each file).
 */
import { attributesOf, escapeXml, unescapeXml } from '../common/xml';
import { MAX_COL } from './a1';

/** The attributes of a <col> that say nothing when off. */
const FLAGS = new Set([
  'hidden',
  'outlineLevel',
  'collapsed',
  'phonetic',
  'customWidth',
  'bestFit',
]);

/** The attributes a <col> run is written with but that say nothing of one column alone. */
const RUN_ATTRIBUTES = new Set(['min', 'max']);

const COLS_BLOCK = /<((?:\w+:)?)cols\b[^>]*?(?:\/>|>([\s\S]*?)<\/(?:\w+:)?cols>)/;
const COL_TAG = /<(?:\w+:)?col\b[^>]*?\/?>/g;

/**
 * Each column's attributes (no `min` or `max`), values decoded, by column; columns with no <col>
 * left out. `withColumnAttributes` escapes them again: read as written, they were escaped twice.
 */
export function columnAttributes(xml: string): Map<number, Record<string, string>> {
  const out = new Map<number, Record<string, string>>();
  const block = COLS_BLOCK.exec(xml);
  if (!block?.[2]) return out;
  for (const match of block[2].matchAll(COL_TAG)) {
    const attributes = attributesOf(match[0]);
    const [min, max] = [Number(attributes.min), Number(attributes.max)];
    if (!Number.isInteger(min) || !Number.isInteger(max)) continue;
    const own: Record<string, string> = {};
    for (const [name, value] of Object.entries(attributes))
      if (!RUN_ATTRIBUTES.has(name)) own[name] = unescapeXml(value);
    for (let c = min; c <= Math.min(max, MAX_COL); c++) out.set(c, own);
  }
  return out;
}

/** Each column's attributes by the column it is in the merged file (`cols` maps the side's; none: they stay). */
export function movedColumnAttributes(
  xml: string,
  cols: { get(c: number): number | null } | undefined,
): Map<number, Record<string, string>> {
  const out = new Map<number, Record<string, string>>();
  for (const [c, attributes] of columnAttributes(xml)) {
    const at = cols ? cols.get(c) : c;
    if (at !== null) out.set(at, attributes);
  }
  return out;
}

/**
 * A column's settings in a canonical form, its style as `style(index)`
 * says it (the default's as none): what the three-way compares.
 */
export function columnSettings(
  attributes: Record<string, string> | undefined,
  style: (index: number) => string,
): string {
  if (!attributes) return '';
  return Object.keys(attributes)
    .toSorted()
    .flatMap((name) => {
      const value = attributes[name];
      if (FLAGS.has(name) && (value === '0' || value === 'false')) return [];
      if (name !== 'style') return [`${name}=${value}`];
      const said = style(Number(value));
      return said ? [`style=${said}`] : [];
    })
    .join('\n');
}

/** The attributes of a <col>, written in a stable order. */
function attributeText(attributes: Record<string, string>): string {
  return Object.entries(attributes)
    .map(([name, value]) => ` ${name}="${escapeXml(value)}"`)
    .join('');
}

/**
 * The part with its <cols> written from `columns` (each column's
 * attributes), runs of alike neighbours as one <col>; no <cols> when there
 * are none. Null when the part has no <sheetData> to put one before.
 */
export function withColumnAttributes(
  xml: string,
  columns: Map<number, Record<string, string>>,
): string | null {
  const sorted = [...columns.keys()].toSorted((a, b) => a - b);
  const block = COLS_BLOCK.exec(xml);
  const prefix = block?.[1] ?? /<(\w+:)?sheetData\b/.exec(xml)?.[1] ?? '';
  const runs: string[] = [];
  for (let i = 0; i < sorted.length;) {
    const min = sorted[i];
    const text = attributeText(columns.get(min) ?? {});
    let max = min;
    while (
      i + 1 < sorted.length &&
      sorted[i + 1] === max + 1 &&
      attributeText(columns.get(sorted[i + 1]) ?? {}) === text
    ) {
      i++;
      max = sorted[i];
    }
    i++;
    runs.push(`<${prefix}col min="${min}" max="${max}"${text}/>`);
  }
  const written = runs.length ? `<${prefix}cols>${runs.join('')}</${prefix}cols>` : '';
  if (block) return xml.slice(0, block.index) + written + xml.slice(block.index + block[0].length);
  if (!written) return xml;
  const data = /<(?:\w+:)?sheetData\b/.exec(xml);
  if (!data) return null;
  return xml.slice(0, data.index) + written + xml.slice(data.index);
}
