/**
 * Text-level XML helpers for editing package parts in place. The writers
 * patch the original XML with regular expressions instead of parsing and
 * re-serialising it, so everything they do not touch keeps its exact bytes.
 */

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

/** What may follow an element's name in its start tag. */
const AFTER_NAME = /[\s/>]/;

/** How many elements named `name` (such as `c` or `w:p`) the XML opens, counted without parsing it. */
export function countElements(xml: string, name: string): number {
  const open = `<${name}`;
  let count = 0;
  for (let at = xml.indexOf(open); at >= 0; at = xml.indexOf(open, at + open.length))
    if (AFTER_NAME.test(xml.charAt(at + open.length))) count++;
  return count;
}

const NAME_CHARACTER = /[\w:.-]/;
const WHITE_SPACE = /\s/;

/**
 * The attributes in the text of a start tag (or a fragment of one), by name,
 * values as written. One pass: each `=` is found once, the name before it and
 * the quoted value after it are read once, so a long or broken tag costs time
 * in proportion to its length.
 */
export function attributesOf(tagText: string): Record<string, string> {
  const out: Record<string, string> = {};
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
      at = equals + 1;
      continue;
    }
    const valueEnd = tagText.indexOf(quote, valueStart + 1);
    if (valueEnd < 0) return out;
    if (nameStart < nameEnd)
      out[tagText.slice(nameStart, nameEnd)] = tagText.slice(valueStart + 1, valueEnd);
    at = valueEnd + 1;
  }
}
