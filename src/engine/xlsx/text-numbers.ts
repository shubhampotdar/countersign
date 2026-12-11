/**
 * Text read as a number: what Excel makes of a text when a formula does
 * arithmetic on it (A1*1, A1+0, --A1) or gives it to VALUE, in the en-US
 * settings, where that is known. The recalculation (recalc.ts
 * `unsureNumberText`) compares it with HyperFormula's reading of the same
 * text, and marks what reads a text the two read apart, or one whose
 * reading here is not known (the tenth review: a number pasted with a
 * no-break space was computed as 5, which Excel reads as #VALUE!).
 */

/** A number as Excel writes one in text: digits with thousands commas in threes, or without, a decimal part. */
const NUMBER = String.raw`(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d*)?|\.\d+`;
const EXPONENT = String.raw`(?:[eE][+-]?\d+)?`;
/** A sign, a leading dollar, the number, a trailing percent. */
const SIGNED = new RegExp(`^([+-]?)(\\$?)(${NUMBER})(${EXPONENT})(%?)$`);
/** A minus in parentheses: (5), ($1,000), (5%). */
const BRACKETED = new RegExp(`^\\((\\$?)(${NUMBER})(${EXPONENT})(%?)\\)$`);
/** A time of day, hours below 24: 9:30, 12:30:15. */
const TIME = /^(\d{1,2}):(\d{2})(?::(\d{2}))?$/;

/** Spaces Excel does not take for spaces in a number: the no-break space and the typographic spaces. */
const NOT_SPACES = /[  -  ]/g;

/** Characters beyond plain ASCII. */
const BEYOND_ASCII = /[^ -~]/;

/**
 * Text with digits Excel may read as a number, a date, a time or a fraction
 * by rules not written here: only digits, spaces and the marks numbers and
 * dates use, or with a month's name, or ending in AM or PM after a digit
 * and the marks numbers use (8:4a and 1:am are times to HyperFormula; the
 * generated test found them). A key such as a20 or k12 is no number to either.
 */
const MAYBE =
  /^[\d\s,./:+\-()$%eE]*$|\d[\s,./:+-]*(?:am|pm|a|p)$|\b(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\b/i;

/**
 * Excel's reading of `text` as a number: the number; null when Excel reads
 * it as #VALUE!; undefined when the reading is not known here (other spaces
 * and digits than plain ASCII, a date, a fraction, a time past a day, a
 * comma not between threes, a currency after the number).
 */
export function excelTextNumber(text: string): number | null | undefined {
  // Excel trims plain spaces only
  const trimmed = text.replace(/^ +| +$/g, '');
  if (BEYOND_ASCII.test(trimmed)) {
    // beside a no-break or a typographic space, a number is not one to Excel; other characters are not known here
    const rest = trimmed.replace(NOT_SPACES, '');
    return rest !== trimmed && !BEYOND_ASCII.test(rest) ? null : undefined;
  }
  if (!trimmed) return null;
  if (/^(true|false)$/i.test(trimmed)) return null;
  const signed = SIGNED.exec(trimmed);
  if (signed) {
    const value = Number(signed[3].replaceAll(',', '') + signed[4]);
    return (signed[1] === '-' ? -value : value) / (signed[5] ? 100 : 1);
  }
  const bracketed = BRACKETED.exec(trimmed);
  if (bracketed)
    return -Number(bracketed[2].replaceAll(',', '') + bracketed[3]) / (bracketed[4] ? 100 : 1);
  const time = TIME.exec(trimmed);
  if (time) {
    const [hours, minutes, seconds] = [Number(time[1]), Number(time[2]), Number(time[3] ?? 0)];
    if (hours < 24 && minutes < 60 && seconds < 60)
      return (hours * 3600 + minutes * 60 + seconds) / 86_400;
    return undefined;
  }
  // a hexadecimal, or any other wording: #VALUE!, unless it may be a date, a time or a fraction
  if (/^0x[\da-f]+$/i.test(trimmed)) return null;
  // an exponent with no digit before it (E8, e-5) is a word, as Excel reads it
  if (/^[^a-z]*e[^a-z]*$/i.test(trimmed) && !/\d[^e]*e/i.test(trimmed)) return null;
  return /\d/.test(trimmed) && MAYBE.test(trimmed) ? undefined : null;
}
