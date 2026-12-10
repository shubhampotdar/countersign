/**
 * The strict grammar of typed values (review 8, item 9): each input is read
 * in one of the forms docs/cli.md lists, kept as text, or refused with what
 * to type. Nothing is guessed.
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { parseUserInput, TYPED_FORMS, typedFormat } from '../../src/engine/xlsx/values';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';

const READ: Array<[typed: string, value: unknown]> = [
  ['1234.5', 1234.5],
  ['1,234.5', 1234.5],
  ['1,234,567', 1_234_567],
  ['-1234.5', -1234.5],
  ['+1', 1],
  ['(1,234.5)', -1234.5],
  ['$1,234.5', 1234.5],
  ['-$5', -5],
  // the sign after the dollar sign reads one way too (review 9)
  ['$-5', -5],
  ['1.5E+3', 1500],
  ['1e5', 100_000],
  ['5.', 5],
  ['.5', 0.5],
  ['00123', 123],
  ['50%', 0.5],
  ['12.5 %', 0.125],
  ['-0', 0],
  ['1e-400', 0],
  [' 42 ', 42],
  ['TRUE', true],
  ['false', false],
  ['', null],
];

const TEXT: string[] = [
  'abc',
  'abc ',
  ' abc',
  ' =1+1',
  '=',
  '12-345',
  '555-1234',
  'Total 5',
  '4 März 2024',
  // written like a date, but no day of the calendar: as typed
  '2024-02-30',
];

const REFUSED_NUMBERS = ['1,50', '1.234,50', '1,2,3', '100)', '(100', '--1', '1 000'];
const REFUSED_DATES = ['3/4/24', '31/12/24', '1/2', '1-2', '5 Jan', 'Jan 5', '5-Jan-24'];

/** Times and a date with a time (the coordinator's decision on review 8): the value Excel stores, the format given. */
const DAY = 86_400;
const TIMES: Array<[typed: string, value: unknown, format: string]> = [
  ['9:30', (9 * 3600 + 30 * 60) / DAY, 'h:mm'],
  ['09:30', (9 * 3600 + 30 * 60) / DAY, 'h:mm'],
  ['0:00', 0, 'h:mm'],
  ['23:59:59', (23 * 3600 + 59 * 60 + 59) / DAY, 'h:mm:ss'],
  ['9:30:15.250', (9 * 3600 + 30 * 60 + 15.25) / DAY, 'h:mm:ss.000'],
  ['9:30 pm', (21 * 3600 + 30 * 60) / DAY, 'h:mm AM/PM'],
  ['9:30PM', (21 * 3600 + 30 * 60) / DAY, 'h:mm AM/PM'],
  ['12:00 am', 0, 'h:mm AM/PM'],
  ['12:15 p.m.', (12 * 3600 + 15 * 60) / DAY, 'h:mm AM/PM'],
  ['2024-03-04 09:30', { date: '2024-03-04T09:30:00.000Z' }, 'yyyy-mm-dd h:mm'],
  ['2024-03-04T09:30:15', { date: '2024-03-04T09:30:15.000Z' }, 'yyyy-mm-dd h:mm:ss'],
  ['4 Mar 2024 9:30 pm', { date: '2024-03-04T21:30:00.000Z' }, 'yyyy-mm-dd h:mm AM/PM'],
  // the date reads one way only (no month 25): a value
  ['25/3/2024 9:30', { date: '2024-03-25T09:30:00.000Z' }, 'yyyy-mm-dd h:mm'],
];

const REFUSED_TIMES: Array<[typed: string, says: string]> = [
  ['25:61', 'is not a time: hours run from 0 to 23'],
  ['9:75', 'is not a time'],
  ['24:00', 'is not a time'],
  ['13:00 pm', '(from 1 to 12 with AM or PM)'],
  ['0:30 am', '(from 1 to 12 with AM or PM)'],
  ['09:30Z', 'has a time zone or an offset, which a cell does not keep'],
  ['+05:30', 'has a time zone or an offset'],
  ['2024-03-04T09:30:15Z', 'has a time zone or an offset'],
  ['2024-03-04 09:30+05:30', 'has a time zone or an offset'],
  ['9:30:15.2500', 'a cell keeps a time to the thousandth of a second'],
  // a date that reads two ways: refused as the date alone is
  ['3/4/2024 9:30', '“3/4/2024” could be 2024-03-04 or 2024-04-03, and a date is not guessed'],
];

describe('typed times, and dates with a time', () => {
  it.each(TIMES)('reads %j as %j, formatted %j', (typed, value, format) => {
    expect(parseUserInput(typed)).toEqual({ value, format });
  });

  it.each(REFUSED_TIMES)('refuses %j: %s', (typed, says) => {
    const parsed = parseUserInput(typed);
    expect(parsed.value).toBeNull();
    expect(parsed.refused).toContain(says);
  });

  it('keeps an apostrophe’s text, and a date with a time that is no day as typed', () => {
    expect(parseUserInput("'9:30")).toEqual({ value: '9:30' });
    expect(parseUserInput('2024-02-30 09:30')).toEqual({ value: '2024-02-30 09:30' });
  });

  it('keeps a cell’s format that shows the time (and the day), and gives one where it does not', () => {
    expect(typedFormat(0.5, undefined, 'h:mm')).toBe('h:mm');
    expect(typedFormat(0.5, 'General', 'h:mm')).toBe('h:mm');
    expect(typedFormat(0.5, 'hh:mm:ss', 'h:mm')).toBe('hh:mm:ss');
    expect(typedFormat(0.5, 'yyyy-mm-dd', 'h:mm')).toBe('h:mm');
    expect(typedFormat({ date: '2024-03-04T09:30:00.000Z' }, 'h:mm', 'yyyy-mm-dd h:mm')).toBe(
      'yyyy-mm-dd h:mm',
    );
    expect(
      typedFormat({ date: '2024-03-04T09:30:00.000Z' }, 'd/m/yyyy h:mm', 'yyyy-mm-dd h:mm'),
    ).toBe('d/m/yyyy h:mm');
  });

  // written into a real workbook, in each date system: the serial Excel stores, read back the same
  const real = readFileSync(join(__dirname, '../fixtures/real/xlsx/xlookup.xlsx'));
  const in1904 = async () => {
    const zip = await JSZip.loadAsync(real);
    const xml = (await zip.file('xl/workbook.xml')?.async('string')) ?? '';
    zip.file(
      'xl/workbook.xml',
      /<workbookPr\b/.test(xml)
        ? xml.replace(/<workbookPr\b/, '<workbookPr date1904="1"')
        : xml.replace('<sheets>', '<workbookPr date1904="1"/><sheets>'),
    );
    return zip.generateAsync({ type: 'nodebuffer' });
  };
  it.each([
    ['9:30', false, 0.395_833_333_333_333_3, 'h:mm'],
    ['9:30', true, 0.395_833_333_333_333_3, 'h:mm'],
    ['9:30:15.250 pm', false, (21 * 3600 + 30 * 60 + 15.25) / DAY, 'h:mm:ss.000 AM/PM'],
    ['2024-03-04 09:30', false, 45_355 + 0.395_833_333_333_333_3, 'yyyy-mm-dd h:mm'],
    ['2024-03-04 09:30', true, 43_893 + 0.395_833_333_333_333_3, 'yyyy-mm-dd h:mm'],
  ] as const)(
    '%j in the %s 1904 system: written as %d, formatted %j',
    async (typed, d1904, serial, format) => {
      const book = d1904 ? await in1904() : real;
      const sheet = (await parseXlsx(book)).sheets[0].name;
      const out = await applyEditsDetailed(book, [
        { kind: 'set', sheet, addr: 'Z40', input: typed },
      ]);
      const model = await parseXlsx(out.buffer);
      expect(model.date1904 === true).toBe(d1904);
      const zip = await JSZip.loadAsync(out.buffer);
      const xml = await Promise.all(
        Object.keys(zip.files)
          .filter((name) => name.startsWith('xl/worksheets/sheet'))
          .map((name) => zip.file(name)?.async('string')),
      );
      const v = xml
        .map((text) => /<c r="Z40"[^>]*><v>([^<]*)<\/v>/.exec(text ?? '')?.[1])
        .find(Boolean);
      expect(Number(v)).toBeCloseTo(serial, 9);
      expect(model.sheets[0].cells['40:26']?.numFmt).toBe(format);
    },
  );
});

describe('typed values', () => {
  it.each(READ)('reads %j as %j', (typed, value) => {
    expect(parseUserInput(typed)).toEqual({ value });
  });

  it.each(TEXT)('keeps %j as text, exactly as typed', (typed) => {
    expect(parseUserInput(typed)).toEqual({ value: typed });
  });

  it('keeps what follows an apostrophe as text, and reads = and more as a formula', () => {
    expect(parseUserInput("'1,50")).toEqual({ value: '1,50' });
    expect(parseUserInput("' 007")).toEqual({ value: ' 007' });
    expect(parseUserInput('=SUM(A1:A3)')).toEqual({ formula: 'SUM(A1:A3)', value: null });
  });

  it.each(REFUSED_NUMBERS)('refuses %j: written like a number in none of the forms', (typed) => {
    const parsed = parseUserInput(typed);
    expect(parsed.value).toBeNull();
    expect(parsed.refused).toContain('a number is not guessed');
    expect(parsed.refused).toContain(TYPED_FORMS.split(';')[0]);
    expect(parsed.refused).toMatch(/or put an apostrophe first to keep it as text$/);
  });

  it.each(REFUSED_DATES)(
    'refuses %j: written like a date or a time in none of the forms',
    (typed) => {
      const parsed = parseUserInput(typed);
      expect(parsed.value).toBeNull();
      expect(parsed.refused).toContain('a date is not guessed');
      expect(parsed.refused).toContain('2024-03-04');
      // the refusal names both forms: a date and a time
      expect(parsed.refused).toContain(TYPED_FORMS.split('; ')[2]);
      expect(parsed.refused).toContain(TYPED_FORMS.split('; ')[3]);
      expect(parsed.refused).toMatch(/or put an apostrophe first to keep it as text$/);
    },
  );

  it('refuses a number beyond Excel’s largest, either side of 0', () => {
    for (const typed of ['1e309', '-1e309', '(1e309)'])
      expect(parseUserInput(typed).refused).toContain('beyond the largest number Excel holds');
  });

  it('says the same forms as docs/cli.md', async () => {
    const { readFile } = await import('node:fs/promises');
    const docs = await readFile(new URL('../../docs/cli.md', import.meta.url), 'utf8');
    expect(docs.replaceAll(/\s+/g, ' ')).toContain(TYPED_FORMS);
  });
});
