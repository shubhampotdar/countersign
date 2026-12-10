/**
 * A typed date is never guessed and never rolls over (review 7, M2). Before,
 * every d/d/yyyy was read month first and the calendar was allowed to roll
 * over: "31/12/2024" became 12 July 2026, "13/1/2024" 1 January 2025,
 * "2/29/2023" 1 March 2023, with no notice and no date format.
 */
import SSF from 'ssf';
import { describe, expect, it } from 'vitest';
import { InvalidEditError } from '../../src/engine/common/errors';
import { mergeWorkbooks } from '../../src/engine/xlsx/merge';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { parseUserInput } from '../../src/engine/xlsx/values';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { itemWorkbook } from './builders/items';

const day = (iso: string): { date: string } => ({ date: `${iso}T00:00:00.000Z` });

describe('what a typed date is', () => {
  it.each([
    ['2024-12-31', '2024-12-31'],
    ['31/12/2024', '2024-12-31'],
    ['12/31/2024', '2024-12-31'],
    ['13/1/2024', '2024-01-13'],
    ['4/4/2024', '2024-04-04'],
    ['31.12.2024', '2024-12-31'],
    ['31 Dec 2024', '2024-12-31'],
    ['31-Dec-2024', '2024-12-31'],
    ['Dec 31, 2024', '2024-12-31'],
    ['December 31 2024', '2024-12-31'],
    ['29 Feb 2024', '2024-02-29'],
  ])('%s is %s', (typed, iso) => {
    expect(parseUserInput(typed)).toEqual({ value: day(iso) });
  });

  it.each(['2/29/2023', '0/5/2024', '32/1/2024', '2024-02-30', '29 Feb 2023', '31 Foo 2024'])(
    '%s is no date: text, as typed',
    (typed) => {
      expect(parseUserInput(typed)).toEqual({ value: typed });
    },
  );

  it('3/4/2024 could be either: refused, with the ISO form of each', () => {
    const parsed = parseUserInput('3/4/2024');
    expect(parsed.refused).toMatch(/2024-03-04/);
    expect(parsed.refused).toMatch(/2024-04-03/);
  });
});

const book = (a1 = 1): Buffer => itemWorkbook({ sheets: [{ name: 'S', rows: [[a1]] }] });

describe('a typed date in an edit', () => {
  it('is written as that date, with a date format the cell did not have', async () => {
    const out = await applyEditsDetailed(book(), [
      { kind: 'set', sheet: 'S', addr: 'A1', input: '31/12/2024' },
    ]);
    const cell = (await parseXlsx(out.buffer)).sheets[0].cells['1:1'];
    expect(cell?.value).toEqual(day('2024-12-31'));
    expect(SSF.is_date(cell?.numFmt ?? 'General')).toBe(true);
  });

  it('an ambiguous one is refused with the reason', async () => {
    await expect(
      applyEditsDetailed(book(), [{ kind: 'set', sheet: 'S', addr: 'A1', input: '3/4/2024' }]),
    ).rejects.toThrow(InvalidEditError);
    await expect(
      applyEditsDetailed(book(), [{ kind: 'set', sheet: 'S', addr: 'A1', input: '3/4/2024' }]),
    ).rejects.toThrow(/2024-03-04/);
  });
});

const conflicted = async () => {
  const [base, main, draft] = await Promise.all([1, 2, 3].map((n) => parseXlsx(book(n))));
  const id = mergeWorkbooks(base, main, draft, {}).conflicts[0].id;
  return (typed: string) => mergeWorkbooks(base, main, draft, { [id]: `custom:${typed}` });
};

describe('a date typed to resolve a conflict', () => {
  it('is that date, with a date format', async () => {
    const merged = (await conflicted())('31/12/2024').model.sheets[0].cells['1:1'];
    expect(merged?.value).toEqual(day('2024-12-31'));
    expect(SSF.is_date(merged?.numFmt ?? 'General')).toBe(true);
  });

  it('an ambiguous one is refused, naming the cell', async () => {
    const resolve = await conflicted();
    expect(() => resolve('3/4/2024')).toThrow(InvalidEditError);
    expect(() => resolve('3/4/2024')).toThrow(/S!A1.*2024-03-04/);
  });
});

describe('a time typed to resolve a conflict', () => {
  it('is that time, a fraction of a day, with a time format', async () => {
    const merged = (await conflicted())('9:30 pm').model.sheets[0].cells['1:1'];
    expect(merged?.value).toBeCloseTo(21.5 / 24, 12);
    expect(merged?.numFmt).toBe('h:mm AM/PM');
  });

  it('one with a zone is refused, naming the cell', async () => {
    const resolve = await conflicted();
    expect(() => resolve('09:30Z')).toThrow(/S!A1.*time zone/);
  });
});

// The web finds the refused cell from these two openings (src/web/typed-refusal.ts): change them
// only together with the web track.
describe('the openings the web reads a refused cell from', () => {
  it('an edit: “Cannot set <sheet>!<cell>: ”', async () => {
    await expect(
      applyEditsDetailed(book(), [{ kind: 'set', sheet: 'S', addr: 'A1', input: '3/4/2024' }]),
    ).rejects.toThrow(/^Cannot set S!A1: “3\/4\/2024” could be /);
  });

  it('a value typed to resolve a conflict: “The value typed for <sheet>!<cell>: ”', async () => {
    const resolve = await conflicted();
    expect(() => resolve('3/4/2024')).toThrow(/^The value typed for S!A1: “3\/4\/2024” could be /);
  });
});
