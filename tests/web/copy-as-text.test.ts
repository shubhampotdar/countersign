// @vitest-environment jsdom
/**
 * Copied cells pasted into a spreadsheet (sixteenth and seventeenth web looks). The copy carries
 * plain text and an HTML table, which Excel takes in preference. In the table:
 *  - every text cell is marked as text (mso-number-format "@"), so "00123", "=SUM(A1)" and
 *    "- see note" paste as typed, not as numbers or formulas;
 *  - a line break in a cell is one Excel keeps in the cell (mso-data-placement:same-cell);
 *  - a number carries its value (x:num) and its number format, so "$84,500,000" pastes as
 *    84500000 shown as before, and a date as its serial number.
 * A table loses tabs and runs of spaces however they are written, so a copy holding any is plain
 * text only.
 */
import { describe, expect, it } from 'vitest';
import type { CellValue, SheetModel } from '../../src/engine/browser';
import { rangeClip } from '../../src/web/components/sheet-grid/range';

interface Given {
  value: CellValue;
  text: string;
  numFmt?: string;
}

function sheetOf(cells: Given[]): SheetModel {
  return {
    name: 'Model',
    rowCount: 1,
    colCount: cells.length,
    cells: Object.fromEntries(cells.map((cell, i) => [`1:${i + 1}`, { r: 1, c: i + 1, ...cell }])),
  } as unknown as SheetModel;
}
const rowOf = (cells: Given[]) => [cells.map((_, i) => ({ r: 1, c: i + 1, side: 'new' as const }))];
const copy = (cells: Given[]) => rangeClip(rowOf(cells), { after: sheetOf(cells) });

/** Each cell of the table as a spreadsheet reads it: its text (a same-cell break as "\n"), its type and format. */
function pasted(html: string) {
  const table = new DOMParser().parseFromString(html, 'text/html');
  return [...table.querySelectorAll('td')].map((td) => {
    const text = [...td.childNodes]
      .map((node) => (node.nodeName === 'BR' ? '\n' : (node.textContent ?? '')))
      .join('');
    const style = td.getAttribute('style') ?? '';
    const format = /mso-number-format:'((?:\\.|[^'\\])*)'/
      .exec(style)?.[1]
      ?.replace(/\\(.)/g, '$1');
    const num = td.getAttribute('x:num');
    return {
      text,
      type: num !== null ? 'number' : format === '@' ? 'text' : 'as shown',
      ...(num !== null ? { value: Number(num) } : {}),
      ...(format && format !== '@' ? { format } : {}),
      breaks: [...td.querySelectorAll('br')].every(
        (br) => br.getAttribute('style') === 'mso-data-placement:same-cell',
      ),
    };
  });
}

describe('a copy for a spreadsheet', () => {
  const cells: Given[] = [
    { value: '=SUM(A1:A3)', text: '=SUM(A1:A3)' },
    { value: '00123', text: '00123' },
    { value: '- see note', text: '- see note' },
    { value: 'line1\nline2', text: 'line1\nline2' },
    { value: 'a<b & "c"', text: 'a<b & "c"' },
    { value: 84_500_000, text: '$84,500,000', numFmt: '"$"#,##0' },
    { value: 0.0668, text: '6.68%', numFmt: '0.00%' },
    { value: -5, text: '-5' },
    { value: { date: '2027-01-01T00:00:00.000Z' }, text: '1 Jan 2027', numFmt: 'd mmm yyyy' },
    { value: true, text: 'TRUE' },
    { value: { error: '#REF!' }, text: '#REF!' },
    { value: null, text: '' },
  ];

  it('keeps the plain text as the cells show it, quoting a cell with a line break', () => {
    expect(copy(cells).text).toBe(
      [
        '=SUM(A1:A3)',
        '00123',
        '- see note',
        '"line1\nline2"',
        // a quote in a cell is doubled and the cell quoted, as a spreadsheet reads it back
        '"a<b & ""c"""',
        '$84,500,000',
        '6.68%',
        '-5',
        '1 Jan 2027',
        'TRUE',
        '#REF!',
        '',
      ].join('\t'),
    );
  });

  it('gives each cell of the table its text and type: text as text, numbers with their value and format', () => {
    const html = copy(cells).html;
    expect(html).not.toBeNull();
    expect(pasted(html ?? '')).toEqual([
      { text: '=SUM(A1:A3)', type: 'text', breaks: true },
      { text: '00123', type: 'text', breaks: true },
      { text: '- see note', type: 'text', breaks: true },
      { text: 'line1\nline2', type: 'text', breaks: true },
      { text: 'a<b & "c"', type: 'text', breaks: true },
      { text: '$84,500,000', type: 'number', value: 84_500_000, format: '"$"#,##0', breaks: true },
      { text: '6.68%', type: 'number', value: 0.0668, format: '0.00%', breaks: true },
      { text: '-5', type: 'number', value: -5, breaks: true },
      { text: '1 Jan 2027', type: 'number', value: 46_388, format: 'd mmm yyyy', breaks: true },
      { text: 'TRUE', type: 'as shown', breaks: true },
      { text: '#REF!', type: 'as shown', breaks: true },
      { text: '', type: 'as shown', breaks: true },
    ]);
  });

  it.each([
    ['a tab', 'a\tb'],
    ['a leading space', '  indented'],
    ['a trailing space', 'end '],
    ['a run of spaces', 'two  spaces'],
  ])('is plain text only when a cell holds %s, which a table would lose', (_, text) => {
    const clip = copy([
      { value: 'plain', text: 'plain' },
      { value: text, text },
    ]);
    expect(clip.html).toBeNull();
    expect(clip.text).toBe(`plain\t${text.includes('\t') ? `"${text}"` : text}`);
  });

  it('takes an edit not yet saved as typed: a number when it reads as one, else text', () => {
    const at = rowOf([
      { value: null, text: '' },
      { value: null, text: '' },
    ]);
    const html = rangeClip(at, {
      after: sheetOf([
        { value: null, text: '' },
        { value: null, text: '' },
      ]),
      edited: new Map([
        ['1:1', '42.5'],
        ['1:2', '007'],
      ]),
    }).html;
    expect(pasted(html ?? '').map(({ text, type }) => ({ text, type }))).toEqual([
      { text: '42.5', type: 'number' },
      { text: '007', type: 'text' },
    ]);
  });
});
