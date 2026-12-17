/**
 * Copied cells pasted into Excel (sixteenth web look): text starting "=", "+", "-" or "@" is read
 * there as a formula. The copy also carries an HTML table, which Excel takes in preference to the
 * plain text, with such cells formatted as text (mso-number-format "@"), so they paste as typed.
 * Numbers, "-5" included, are left as numbers.
 */
import { describe, expect, it } from 'vitest';
import type { SheetModel } from '../../src/engine/browser';
import { rangeClip } from '../../src/web/components/sheet-grid/range';

const words = ['=SUM(A1:A3)', '+44 20 7946 0000', '-5', '@risk', '- see note', 'a<b & c', '1,000'];
const AFTER = {
  name: 'Model',
  rowCount: 1,
  colCount: words.length,
  cells: Object.fromEntries(
    words.map((text, i) => [`1:${i + 1}`, { r: 1, c: i + 1, value: text, text }]),
  ),
} as unknown as SheetModel;
const row = [words.map((_, i) => ({ r: 1, c: i + 1, side: 'new' as const }))];

describe('a copy for a spreadsheet', () => {
  it('keeps the plain text as the cells show it', () => {
    expect(rangeClip(row, { after: AFTER }).text).toBe(words.join('\t'));
  });

  it('marks as text, in its HTML, each cell Excel would read as a formula, and no other', () => {
    const cells = [
      ...rangeClip(row, { after: AFTER }).html.matchAll(/<td( style="[^"]*")?>([^<]*)<\/td>/g),
    ].map(([, style, text]) => ({
      text,
      asText: Boolean(style?.includes("mso-number-format:'\\@'")),
    }));
    expect(cells).toEqual([
      { text: '=SUM(A1:A3)', asText: true },
      { text: '+44 20 7946 0000', asText: true },
      { text: '-5', asText: false },
      { text: '@risk', asText: true },
      { text: '- see note', asText: true },
      { text: 'a&lt;b &amp; c', asText: false },
      { text: '1,000', asText: false },
    ]);
  });
});
