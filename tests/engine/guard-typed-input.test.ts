/**
 * Guard O (review 7): typed input. A generated number of up to 15
 * significant digits is stored as typed; a typed date is that date or
 * refused, and a day that does not exist is never another day; two constants
 * that differ make a diff entry, are written by an edit, carried by a merge
 * and held by the self-check.
 */
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { parseUserInput } from '../../src/engine/xlsx/values';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { itemWorkbook } from './builders/items';

let seed = 11;
const next = (n: number): number => {
  seed = (seed * 1103515245 + 12345) % 2147483648;
  return seed % n;
};

/** A number of `digits` significant digits, at a scale from 1e-6 to 1e14. */
function generatedNumber(digits: number): number {
  let text = String(1 + next(9));
  for (let i = 1; i < digits; i++) text += String(next(10));
  const scale = next(21) - 6;
  return Number(`${text}e${scale - digits + 1}`);
}

/** The ways a person types a number. */
const typings = (n: number): string[] => {
  const plain = String(n).includes('e') ? n.toPrecision(15).replace(/\.?0+$/, '') : String(n);
  const forms = [plain, `-${plain}`];
  if (Number.isInteger(n) && n >= 1000 && n < 1e15) forms.push(n.toLocaleString('en-US'));
  return forms;
};

/** A typed date's value: the day, at midnight UTC. */
const day = (y: number, m: number, d: number): string =>
  new Date(Date.UTC(y, m - 1, d)).toISOString();
const dateOf = (value: unknown): string | undefined =>
  value && typeof value === 'object' && 'date' in value ? String(value.date) : undefined;
const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

describe('guard O: typed numbers', () => {
  it('up to 15 significant digits: stored as typed, with nothing cut', () => {
    const wrong: string[] = [];
    for (let i = 0; i < 2000; i++) {
      const n = generatedNumber(1 + (i % 15));
      for (const typed of typings(n)) {
        const parsed = parseUserInput(typed);
        const want = Number(typed.replace(/,/g, ''));
        if (parsed.value !== want || parsed.cut !== undefined || parsed.formula)
          wrong.push(`${typed} -> ${String(parsed.value)}${parsed.cut ? ' (cut)' : ''}`);
      }
    }
    expect(wrong).toEqual([]);
  });
});

const pad = (n: number): string => String(n).padStart(2, '0');

describe('guard O: typed times', () => {
  it('a real time, on the 24-hour clock or with AM or PM, alone or after a date: that moment, its format given', () => {
    const wrong: string[] = [];
    for (let i = 0; i < 1500; i++) {
      const [h, m, sec, ms] = [next(24), next(60), next(60), next(1000)];
      const seconds = h * 3600 + m * 60;
      const half = h < 12 ? 'AM' : 'PM';
      const twelve = h % 12 === 0 ? 12 : h % 12;
      const forms: Array<[typed: string, seconds: number, format: string]> = [
        [`${h}:${pad(m)}`, seconds, 'h:mm'],
        [`${pad(h)}:${pad(m)}:${pad(sec)}`, seconds + sec, 'h:mm:ss'],
        [
          `${h}:${pad(m)}:${pad(sec)}.${String(ms).padStart(3, '0')}`,
          seconds + sec + ms / 1000,
          'h:mm:ss.000',
        ],
        [`${twelve}:${pad(m)} ${next(2) ? half : half.toLowerCase()}`, seconds, 'h:mm AM/PM'],
        [`${twelve}:${pad(m)}${half}`, seconds, 'h:mm AM/PM'],
      ];
      for (const [typed, want, format] of forms) {
        const parsed = parseUserInput(typed);
        if (Math.abs((parsed.value as number) * 86_400 - want) > 1e-6 || parsed.format !== format)
          wrong.push(`${typed} -> ${JSON.stringify(parsed)}`);
        const y = 1901 + next(198);
        const iso = `${y}-03-04`;
        const dated = parseUserInput(`${iso}${next(2) ? 'T' : ' '}${typed}`);
        const at = new Date(Date.UTC(y, 2, 4) + Math.round(want * 1000)).toISOString();
        if (dateOf(dated.value) !== at || dated.format !== `yyyy-mm-dd ${format}`)
          wrong.push(`${iso} ${typed} -> ${JSON.stringify(dated)}`);
      }
    }
    expect(wrong).toEqual([]);
  });

  it('no time of the clock, a zone, or more than thousandths: refused, never another time', () => {
    const wrong: string[] = [];
    for (let i = 0; i < 500; i++) {
      const [h, m] = [24 + next(76), next(60)];
      const wrongTimes = [
        `${h}:${pad(m)}`,
        `${next(24)}:${60 + next(40)}`,
        `${next(24)}:${pad(next(60))}:${60 + next(40)}`,
        `${13 + next(87)}:${pad(m)} pm`,
        `${next(24)}:${pad(m)}Z`,
        `${next(24)}:${pad(m)}+${pad(next(13))}:00`,
        `${next(24)}:${pad(m)}:00.${1000 + next(9000)}`,
      ];
      for (const typed of wrongTimes) {
        const parsed = parseUserInput(typed);
        if (!parsed.refused || parsed.value !== null)
          wrong.push(`${typed} -> ${JSON.stringify(parsed)}`);
      }
    }
    expect(wrong).toEqual([]);
  });
});

describe('guard O: typed dates', () => {
  it('a real day, typed as ISO, with a month name, or in the one numeric reading: that day', () => {
    const wrong: string[] = [];
    for (let i = 0; i < 1500; i++) {
      const y = 1901 + next(198);
      const m = 1 + next(12);
      const d = 1 + next(new Date(Date.UTC(y, m, 0)).getUTCDate());
      const want = day(y, m, d);
      const forms = [
        `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`,
        `${d} ${MONTHS[m - 1]} ${y}`,
        `${MONTHS[m - 1]} ${d}, ${y}`,
      ];
      // a numeric date has one reading only when the day is over 12, or day and month agree
      if (d > 12 || d === m) forms.push(`${d}/${m}/${y}`, `${m}/${d}/${y}`);
      for (const typed of forms) {
        const parsed = parseUserInput(typed);
        if (dateOf(parsed.value) !== want || parsed.refused)
          wrong.push(`${typed} -> ${JSON.stringify(parsed.value)}`);
      }
      // both readings real and different: refused, never one of them
      if (d <= 12 && d !== m) {
        const parsed = parseUserInput(`${d}/${m}/${y}`);
        if (!parsed.refused) wrong.push(`${d}/${m}/${y} not refused -> ${String(parsed.value)}`);
      }
    }
    expect(wrong).toEqual([]);
  });

  it.each([
    '2023-02-29',
    '2024-04-31',
    '2024-13-01',
    '2024-00-10',
    '2024-06-00',
    '31/02/2024',
    '30 Feb 2024',
    'Feb 30, 2024',
    '31/04/2024',
    '32/1/2024',
    '13/13/2024',
  ])('%s, a day that does not exist, is never a date', (typed) => {
    const { value } = parseUserInput(typed);
    expect(typeof value).not.toBe('number');
    expect(dateOf(value)).toBeUndefined();
  });
});

const book = (a1: number): Buffer => itemWorkbook({ sheets: [{ name: 'S', rows: [[a1], [100]] }] });

const other = (a1: number): Buffer =>
  itemWorkbook({ sheets: [{ name: 'S', rows: [[a1], [200]] }] });

const A1 = async (bytes: Buffer): Promise<unknown> =>
  (await parseXlsx(bytes)).sheets[0].cells['1:1']?.value;

describe('guard O: constants that differ', () => {
  /** A number and one differing from it in its last significant digit. */
  const pairs = Array.from({ length: 12 }, (_, i) => {
    const was = generatedNumber(4 + i);
    const digits = Number(was.toPrecision(15)) === was ? 15 : 4 + i;
    const step = 10 ** (Math.floor(Math.log10(Math.abs(was))) - digits + 1);
    return [was, Number((was + step).toPrecision(digits))] as const;
  }).filter(([was, now]) => was !== now);

  it.each(pairs)(
    '%d and %d: a diff entry, written, merged and held by the self-check',
    async (was, now) => {
      const diff = xlsxEngine.diff(await parseXlsx(book(was)), await parseXlsx(book(now)));
      expect(diff.counts.input).toBe(1);
      const edited = await applyEditsDetailed(book(was), [
        { kind: 'set', sheet: 'S', addr: 'A1', input: String(now) },
      ]);
      expect(await A1(edited.buffer)).toBe(now);
      const [base, main, draft] = [book(was), other(was), book(now)];
      const result = xlsxEngine.merge(
        await parseXlsx(base),
        await parseXlsx(main),
        await parseXlsx(draft),
        {},
      );
      const written = await result.write({ base, main, branch: draft });
      expect(await A1(written.buffer)).toBe(now);
      expect(result.selfCheck(await parseXlsx(written.buffer)).ok).toBe(true);
      expect(result.selfCheck(await parseXlsx(main)).ok).toBe(false);
    },
  );
});
