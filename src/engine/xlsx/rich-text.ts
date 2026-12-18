/**
 * A cell's rich text: its runs, each a piece of the text with a font of its
 * own (a word struck through, a clause in bold). A cell's content is its
 * value and its runs (eleventh review, must 2): a side that only reformats
 * the runs changed the cell, the merge takes that side's runs, and a side
 * that rewords the cell while the other reformats it is a conflict.
 *
 * The runs are held as the reader (ExcelJS) gives them, the same array for
 * every cell showing one shared string, and compared by a canonical key.
 */
import { escapeXml } from '../common/xml';
import { encodeOoxmlText } from './ooxml-text';

/** One run: its text and its font as the reader gives it (bold, italic, strike, colour, size...). */
export interface RichRun {
  text: string;
  font?: Record<string, unknown>;
}

/** Whether a font sets anything at all. */
const fontSets = (font: Record<string, unknown> | undefined): boolean =>
  !!font && Object.values(font).some((value) => value !== undefined && value !== false);

/** The runs of a value as the reader gives it, or undefined when it is plain text (no run sets a font). */
export function runsOf(raw: unknown): RichRun[] | undefined {
  if (typeof raw !== 'object' || raw === null || !('richText' in raw)) return undefined;
  const runs = (raw as { richText: unknown }).richText;
  if (!Array.isArray(runs)) return undefined;
  const typed = runs as RichRun[];
  return typed.some((run) => fontSets(run.font)) ? typed : undefined;
}

/** JSON with the keys of every object in order, undefined and false properties left out. */
function canonical(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(canonical);
  if (typeof value !== 'object' || value === null) return value;
  const out: Record<string, unknown> = {};
  for (const key of Object.keys(value).toSorted()) {
    const item = (value as Record<string, unknown>)[key];
    if (item === undefined || item === false) continue;
    out[key] = canonical(item);
  }
  return out;
}

const keys = new WeakMap<RichRun[], string>();

/** The runs as one comparable string: '' for plain text. */
export function runsKey(runs: RichRun[] | undefined): string {
  if (!runs) return '';
  let key = keys.get(runs);
  if (key === undefined) {
    key = JSON.stringify(
      runs.map((run) => [run.text, fontSets(run.font) ? canonical(run.font) : null]),
    );
    keys.set(runs, key);
  }
  return key;
}

/** Whether two cells' runs are the same (plain text has none). */
export const sameRuns = (a: RichRun[] | undefined, b: RichRun[] | undefined): boolean =>
  a === b || runsKey(a) === runsKey(b);

const str = (value: unknown): string => escapeXml(String(value));

/** A colour as the file format writes it: rgb, theme (with a tint), or indexed. */
function colourXml(colour: unknown): string {
  if (typeof colour !== 'object' || colour === null) return '';
  const c = colour as { argb?: string; theme?: number; tint?: number; indexed?: number };
  const tint = c.tint === undefined ? '' : ` tint="${str(c.tint)}"`;
  if (c.argb !== undefined) return `<color rgb="${str(c.argb)}"${tint}/>`;
  if (c.theme !== undefined) return `<color theme="${str(c.theme)}"${tint}/>`;
  if (c.indexed !== undefined) return `<color indexed="${str(c.indexed)}"${tint}/>`;
  return '';
}

/** An element written when it is set: <b/>. */
const flag = (name: string, set: unknown): string => (set ? `<${name}/>` : '');

/** An element with a value, written when there is one: <sz val="11"/>. */
const val = (name: string, value: unknown): string =>
  value === undefined || value === null ? '' : `<${name} val="${str(value)}"/>`;

/** A run's font as <rPr>, its children in the order the file format requires. */
function fontXml(font: Record<string, unknown>): string {
  const underline =
    font.underline === true || font.underline === 'single'
      ? '<u/>'
      : typeof font.underline === 'string' && font.underline !== 'none'
        ? `<u val="${str(font.underline)}"/>`
        : '';
  return (
    '<rPr>' +
    val('rFont', font.name) +
    val('charset', font.charset) +
    val('family', font.family) +
    flag('b', font.bold) +
    flag('i', font.italic) +
    flag('strike', font.strike) +
    flag('outline', font.outline) +
    flag('shadow', font.shadow) +
    flag('condense', font.condense) +
    flag('extend', font.extend) +
    colourXml(font.color) +
    val('sz', font.size) +
    underline +
    val('vertAlign', font.vertAlign) +
    val('scheme', font.scheme) +
    '</rPr>'
  );
}

/** The runs as the content of an inline string (<is>). */
export function runsXml(runs: RichRun[]): string {
  return runs
    .map(
      (run) =>
        `<r>${run.font && fontSets(run.font) ? fontXml(run.font) : ''}<t xml:space="preserve">${escapeXml(encodeOoxmlText(run.text))}</t></r>`,
    )
    .join('');
}
