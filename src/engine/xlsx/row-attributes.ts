/**
 * A row's own settings, which live on its <row> tag inside the cells and
 * which the cell model does not hold: its height, whether it is hidden, its
 * outline (grouping) level and whether its group is collapsed, its borders'
 * thickness, whether its phonetic text shows, the style of its empty cells. The unmodelled merge
 * (unmodelled.ts) merges them three ways row by row.
 */
import { attributesOf } from '../common/xml';
import type { AxisMap } from './formula';

/**
 * The attributes of a <row> tag that are a row's settings: its style (`s`,
 * an index into the styles part, applied when `customFormat` is on) among
 * them, which the merge carries only where both files number styles alike.
 */
export const ROW_SETTINGS = [
  's',
  'customFormat',
  'ht',
  'customHeight',
  'hidden',
  'outlineLevel',
  'collapsed',
  'thickTop',
  'thickBot',
  'ph',
] as const;

/** A <row> tag, open or empty; `rowBreaks` and the like are not matched. */
const ROW_TAG = /<((?:\w+:)?)row\b([^>]*?)(\/?)>/g;

/** A row's settings in a canonical form: `name=value` pairs, sorted; '' for none. */
function settingsOf(tag: string): string {
  const attributes = attributesOf(tag);
  return ROW_SETTINGS.filter((name) => attributes[name] !== undefined)
    .map((name) => `${name}=${attributes[name]}`)
    .join(' ');
}

/** Each row's settings in a worksheet part, by row number, rows with none left out. */
export function rowSettings(xml: string): Map<number, string> {
  const out = new Map<number, string>();
  const data = sheetDataRange(xml);
  if (!data) return out;
  for (const match of xml.slice(data.from, data.to).matchAll(ROW_TAG)) {
    const r = Number(attributesOf(match[0]).r);
    const settings = settingsOf(match[0]);
    if (Number.isInteger(r) && settings) out.set(r, settings);
  }
  return out;
}

/** Each row's settings, by the row it is in the merged file (`rows` maps the side's rows; none: they stay). */
export function movedRowSettings(xml: string, rows: AxisMap | undefined): Map<number, string> {
  const out = new Map<number, string>();
  for (const [r, settings] of rowSettings(xml)) {
    const at = rows ? rows.get(r) : r;
    if (at !== null) out.set(at, settings);
  }
  return out;
}

/** Where the cells are: just after <sheetData>'s tag, to its end tag. */
function sheetDataRange(xml: string): { from: number; to: number; empty: boolean } | null {
  const open = /<(?:\w+:)?sheetData\b[^>]*?(\/?)>/.exec(xml);
  if (!open) return null;
  const from = open.index + open[0].length;
  if (open[1]) return { from: open.index, to: from, empty: true };
  const end = /<\/(?:\w+:)?sheetData>/.exec(xml.slice(from));
  if (!end) return null;
  return { from, to: from + end.index, empty: false };
}

/**
 * The part with row `r`'s settings made `settings` (canonical, as
 * `rowSettings` gives them; '' for none): its tag's settings replaced, or a
 * row of no cells added in its place when there is none.
 */
export function withRowSettings(xml: string, r: number, settings: string): string | null {
  const data = sheetDataRange(xml);
  if (!data) return null;
  const wanted = settings ? settings.split(' ').map((pair) => pair.split('=')) : [];
  const text = wanted.map(([name, value]) => ` ${name}="${value}"`).join('');
  if (data.empty) {
    if (!text) return xml;
    const tag = xml.slice(data.from, data.to);
    const prefix = /^<(\w+:)?/.exec(tag)?.[1] ?? '';
    return `${xml.slice(0, data.from)}${tag.replace(/\s*\/>$/, '>')}<${prefix}row r="${r}"${text}/></${prefix}sheetData>${xml.slice(data.to)}`;
  }
  const inner = xml.slice(data.from, data.to);
  for (const match of inner.matchAll(ROW_TAG)) {
    const at = Number(attributesOf(match[0]).r);
    if (at < r) continue;
    const start = data.from + (match.index ?? 0);
    if (at === r) {
      let tag = match[0];
      for (const name of ROW_SETTINGS)
        tag = tag.replace(new RegExp(`\\s${name}\\s*=\\s*("[^"]*"|'[^']*')`), '');
      tag = tag.replace(/\s*(\/?)>$/, `${text}$1>`);
      return xml.slice(0, start) + tag + xml.slice(start + match[0].length);
    }
    if (!text) return xml;
    return `${xml.slice(0, start)}<${match[1]}row r="${r}"${text}/>${xml.slice(start)}`;
  }
  if (!text) return xml;
  const prefix = /<(\w+:)?sheetData\b/.exec(xml)?.[1] ?? '';
  return `${xml.slice(0, data.to)}<${prefix}row r="${r}"${text}/>${xml.slice(data.to)}`;
}
