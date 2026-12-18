/**
 * SpreadsheetML's escapes for characters XML cannot hold (ECMA-376 Part 1,
 * 22.9.2.19 ST_Xstring): a carriage return written raw becomes a line feed
 * in any XML reader, and most control characters are not allowed at all, so
 * Excel writes each as _xHHHH_ (CHAR(13) as _x000D_), and an underscore that
 * would start such text as _x005F_. ExcelJS leaves them as written:
 * "Qualification structure, 1992 - 2022, _x000D_All industries" was read for
 * a cell whose formula gives a carriage return there (the 200-workbook
 * calibration), so equal texts read as different and a reviewer saw the
 * escape. The reader decodes cell values, rich-text runs, formula results
 * and notes; each writer encodes them again.
 */

const ESCAPED = /_x([0-9A-Fa-f]{4})_/g;
const STARTS_ESCAPE = /^_x[0-9A-Fa-f]{4}_/;

/** Text as SpreadsheetML stores it, decoded: each _xHHHH_ the character it stands for. */
export function decodeOoxmlText(text: string): string {
  if (!text.includes('_x')) return text;
  return text.replace(ESCAPED, (_, hex: string) => String.fromCharCode(parseInt(hex, 16)));
}

/**
 * Text ExcelJS read from shared strings or rich text, whose escapes it
 * decodes only in capitals (_x000D_): the ones it left, written with a small
 * hex letter (_x000d_), decoded too (the twenty-third review, minor 8).
 */
export function decodeLeftEscapes(text: string): string {
  if (!text.includes('_x')) return text;
  return text.replace(ESCAPED, (whole, hex: string) =>
    /[a-f]/.test(hex) ? String.fromCharCode(parseInt(hex, 16)) : whole,
  );
}

/** A character written escaped: one XML cannot hold, and a carriage return; a tab and a line feed are written as they are. */
function unwritable(code: number): boolean {
  if (code < 0x20) return code !== 0x09 && code !== 0x0a;
  return code === 0xfffe || code === 0xffff;
}

/** Text as SpreadsheetML stores it: what `decodeOoxmlText` reads back as `text`. */
export function encodeOoxmlText(text: string): string {
  let at = 0;
  while (at < text.length && !unwritable(text.charCodeAt(at)) && text[at] !== '_') at++;
  if (at === text.length) return text;
  let out = text.slice(0, at);
  for (let i = at; i < text.length; i++) {
    const code = text.charCodeAt(i);
    if (text[i] === '_' && STARTS_ESCAPE.test(text.slice(i, i + 7))) out += '_x005F_';
    else if (unwritable(code)) out += `_x${code.toString(16).toUpperCase().padStart(4, '0')}_`;
    else out += text[i];
  }
  return out;
}
