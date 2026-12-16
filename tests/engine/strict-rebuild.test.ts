/**
 * A Strict Open XML workbook the merge rebuilds (the sixteenth review,
 * minor 2). The rebuild writes Transitional Open XML only; a Strict file came
 * out Transitional with nothing said. Now the notice says so, and how to keep
 * the Strict form.
 */
import { describe, expect, it } from 'vitest';
import { formOfPackage } from '../../src/engine/common/namespaces';
import { readWorkbook } from '../../src/engine/xlsx/workbook-package';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { DEFAULT_LIMITS } from '../../src/engine/common/limits';
import { itemParts } from './builders/items';
import { toStrict } from './builders/strict';
import { buildZip } from './builders/zip';

const rows = [
  ['Name', 'Amount'],
  ['A', 1],
  ['B', 2],
];
const book = (spec: Parameters<typeof itemParts>[0], strict: boolean) => {
  const bytes = buildZip(itemParts(spec));
  return strict ? toStrict(bytes) : bytes;
};

async function rebuilt(strict: boolean) {
  const base = book({ sheets: [{ name: 'S', rows }] }, strict);
  const main = book({ sheets: [{ name: 'S', rows: [...rows, ['C', 3]] }] }, strict);
  // the draft adds a sheet with a note: the rebuild writer writes the whole workbook
  const draft = book(
    {
      sheets: [
        { name: 'S', rows },
        { name: 'New', rows: [['x', 5]], notes: { A1: 'on new' } },
      ],
    },
    strict,
  );
  const [b, m, d] = await Promise.all([base, main, draft].map((file) => xlsxEngine.parse(file)));
  const result = xlsxEngine.merge(b, m, d, {});
  const written = await result.write({ base, main, branch: draft });
  return { written, check: result.selfCheck(await xlsxEngine.parse(written.buffer)) };
}

const STRICT_NOTICE = /is in Strict Open XML; the rebuilt file is in Transitional Open XML/;

describe('a Strict workbook rebuilt (the sixteenth review, minor 2)', () => {
  it('comes out Transitional, and the notice says so', async () => {
    const { written, check } = await rebuilt(true);
    expect(written.writer).toBe('rebuild');
    expect(formOfPackage(readWorkbook(written.buffer, DEFAULT_LIMITS))).toBe('transitional');
    expect(written.notices.some((notice) => STRICT_NOTICE.test(notice))).toBe(true);
    expect(check.ok).toBe(true);
  });

  it('a Transitional workbook rebuilt says nothing of the form', async () => {
    const { written } = await rebuilt(false);
    expect(written.writer).toBe('rebuild');
    expect(written.notices.some((notice) => STRICT_NOTICE.test(notice))).toBe(false);
  });
});
