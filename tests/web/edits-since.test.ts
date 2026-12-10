/**
 * What is left to save once a save that owned some edits went through: what was typed since, and
 * nothing the save sent. Rows inserted or deleted since move the cells it sent; a place sent and
 * then put back is left to save as it was, since the new version holds what was sent.
 */
import { describe, expect, it } from 'vitest';
import { anySince, docEditsSince, sheetEditsSince } from '../../src/web/pages/editor/edits-since';

const ORIGINAL: Record<string, string> = { '1:1': '1100', '2:1': '2200', '3:1': '3300' };
const originalAt = (_sheet: string, key: string): string => ORIGINAL[key] ?? '';

describe('a workbook', () => {
  const sent = { typed: { Inputs: { '1:1': '4242' } }, rowEdits: [], message: 'Rent' };

  it('leaves nothing when nothing was typed since', () => {
    const left = sheetEditsSince(sent, sent, originalAt);
    expect(anySince(left)).toBe(false);
    expect(left.message).toBe('');
  });

  it('leaves a cell typed again, and one typed new, but not one sent as it is', () => {
    const now = {
      typed: { Inputs: { '1:1': '4343', '2:1': '5151' } },
      rowEdits: [],
      message: 'Rent',
    };
    expect(sheetEditsSince(sent, now, originalAt).typed).toEqual({
      Inputs: { '1:1': '4343', '2:1': '5151' },
    });
    const same = { ...now, typed: { Inputs: { '1:1': '4242', '2:1': '5151' } } };
    expect(sheetEditsSince(sent, same, originalAt).typed).toEqual({ Inputs: { '2:1': '5151' } });
  });

  it('leaves a cell sent and put back since, as it was before', () => {
    const now = { typed: { Inputs: {} }, rowEdits: [], message: 'Rent' };
    const left = sheetEditsSince(sent, now, originalAt);
    expect(left.typed).toEqual({ Inputs: { '1:1': '1100' } });
    expect(anySince(left)).toBe(true);
  });

  it('follows the cells it sent through a row inserted since, which is left to save', () => {
    const insert = { kind: 'insertRow' as const, sheet: 'Inputs', row: 1 };
    // the row went in above: what was sent at row 1 is now at row 2
    const now = { typed: { Inputs: { '2:1': '4242' } }, rowEdits: [insert], message: 'Rent' };
    const left = sheetEditsSince(sent, now, originalAt);
    expect(left.typed).toEqual({});
    expect(left.rowEdits).toEqual([insert]);
  });

  it('keeps only the rows changed after the ones it sent', () => {
    const first = { kind: 'insertRow' as const, sheet: 'Inputs', row: 5 };
    const later = { kind: 'deleteRow' as const, sheet: 'Inputs', row: 7 };
    const withRow = { ...sent, rowEdits: [first] };
    const now = { ...withRow, rowEdits: [first, later] };
    expect(sheetEditsSince(withRow, now, originalAt).rowEdits).toEqual([later]);
  });

  it('keeps the note only if it was changed since', () => {
    const now = { ...sent, typed: { Inputs: { '1:1': '4343' } }, message: 'Rent, and more' };
    expect(sheetEditsSince(sent, now, originalAt).message).toBe('Rent, and more');
  });
});

const original = (index: number): string => `Clause ${index + 1}: original.`;

describe('a document', () => {
  const sent = { blocks: [[0, 'Clause 1: 4242.']] as [number, string][], message: '' };

  it('leaves nothing when nothing was typed since', () => {
    expect(anySince(docEditsSince(sent, sent, original))).toBe(false);
  });

  it('leaves a paragraph typed again, or new, and one put back as it was', () => {
    const now = {
      blocks: [
        [0, 'Clause 1: 4343.'],
        [1, 'Clause 2: 5151.'],
      ] as [number, string][],
      message: '',
    };
    expect(docEditsSince(sent, now, original).blocks).toEqual(now.blocks);
    const back = { blocks: [] as [number, string][], message: '' };
    expect(docEditsSince(sent, back, original).blocks).toEqual([[0, 'Clause 1: original.']]);
  });

  it('does not count a note alone as something to save', () => {
    expect(anySince(docEditsSince(sent, { ...sent, message: 'later' }, original))).toBe(false);
  });
});
