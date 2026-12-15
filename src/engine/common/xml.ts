/**
 * Text-level XML helpers: escaping, and reading or changing the attribute
 * text of one start tag. The writers find elements through the scanner
 * (`xml-edit.ts`) and edit by splicing at its offsets, so everything they do
 * not touch keeps its exact bytes; these helpers read only the small pieces
 * of text the scanner has cut out and checked.
 */
import { forward } from './must';

export function escapeXml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

const MAX_CODE_POINT = 0x10ffff;

export function unescapeXml(text: string): string {
  return text
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&#(x[0-9a-fA-F]+|\d+);/g, (entity, code: string) => {
      const point = code.startsWith('x') ? parseInt(code.slice(1), 16) : Number(code);
      // a reference past the last Unicode code point is not a character: leave it as written
      return point <= MAX_CODE_POINT ? String.fromCodePoint(point) : entity;
    })
    .replace(/&amp;/g, '&');
}

const NAME_CHARACTER = /[\w:.-]/;
const WHITE_SPACE = /\s/;

/** Where one attribute is in the text of a start tag: its name, and its value between the quotes. */
export interface AttributeSpan {
  name: string;
  nameStart: number;
  valueStart: number;
  valueEnd: number;
}

/**
 * The attributes in the text of a start tag (or a fragment of one), in order.
 * One pass: each `=` is found once, the name before it and the quoted value
 * after it are read once, so a long or broken tag costs time in proportion to
 * its length. On a tag the scanner has checked, this reads exactly what an XML
 * parser reads; on anything else it skips what it cannot read.
 */
export function attributeSpans(tagText: string): AttributeSpan[] {
  const out: AttributeSpan[] = [];
  for (let at = 0; ;) {
    const equals = tagText.indexOf('=', at);
    if (equals < 0) return out;
    let nameEnd = equals;
    while (nameEnd > at && WHITE_SPACE.test(tagText[nameEnd - 1])) nameEnd--;
    let nameStart = nameEnd;
    while (nameStart > at && NAME_CHARACTER.test(tagText[nameStart - 1])) nameStart--;
    let valueStart = equals + 1;
    while (WHITE_SPACE.test(tagText[valueStart] ?? '')) valueStart++;
    const quote = tagText[valueStart];
    if (quote !== '"' && quote !== "'") {
      at = forward(equals + 1, at, 'reading attributes');
      continue;
    }
    const valueEnd = tagText.indexOf(quote, valueStart + 1);
    if (valueEnd < 0) return out;
    if (nameStart < nameEnd)
      out.push({
        name: tagText.slice(nameStart, nameEnd),
        nameStart,
        valueStart: valueStart + 1,
        valueEnd,
      });
    at = forward(valueEnd + 1, at, 'reading attributes');
  }
}

/** The attributes in the text of a start tag, by name, values as written. */
export function attributesOf(tagText: string): Record<string, string> {
  const out: Record<string, string> = {};
  for (const span of attributeSpans(tagText))
    out[span.name] = tagText.slice(span.valueStart, span.valueEnd);
  return out;
}

/**
 * Set (or remove with null) one attribute in the text of a start tag, keeping
 * the others as written, quotes and order included. `text` is a tag's
 * attributes, or a whole start tag with its `>` or `/>`: an attribute added
 * goes inside the tag, never after it. `value` is written as it is: escape it
 * first.
 */
export function setAttribute(text: string, name: string, value: string | null): string {
  const span = attributeSpans(text).find((candidate) => candidate.name === name);
  if (!span) {
    if (value === null) return text;
    const close = /\s*\/?>$/.exec(text);
    const at = close ? close.index : text.length;
    return `${text.slice(0, at)} ${name}="${value}"${text.slice(at)}`;
  }
  if (value !== null)
    return text.slice(0, span.nameStart) + `${name}="${value}"` + text.slice(span.valueEnd + 1);
  let from = span.nameStart;
  while (from > 0 && WHITE_SPACE.test(text[from - 1])) from--;
  return text.slice(0, from) + text.slice(span.valueEnd + 1);
}
