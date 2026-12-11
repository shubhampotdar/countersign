/**
 * Every number a page shows about a comparison is one the engine counted and the contract carries:
 * the web never adds, subtracts or fills in a comparison's counts (a count it does not have is shown
 * as not known, never as 0). This fails on arithmetic over a count field anywhere in the web: an
 * operator beside one, `?? 0` after one, or a `reduce` over one.
 */
import { readdirSync, readFileSync } from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';

/** The count fields of a comparison (workbook, sheet, document, merge preview, run). */
const FIELD =
  'input|formula|hardcoded|format|recalc|rowsInserted|rowsDeleted|colsInserted|colsDeleted|' +
  'sheetsAdded|sheetsRemoved|sheetsRenamed|modified|inserted|deleted|moved|items|wordsAdded|' +
  'wordsRemoved|changes|edits|fromMain|fromBranch|both|count|formulaOnly|rowsAdded|colsAdded|' +
  'linesInserted|linesDeleted|alsoDifferent';

const ARITHMETIC: RegExp[] = [
  // a count, then an operator: `counts.input +`
  new RegExp(`\\.(${FIELD})\\b\\??\\s*[-+*/](?![-+=])`),
  // an operator, then a count: `- counts.hardcoded`, `+ (counts.formula`
  new RegExp(`[-+*/]\\s*\\(?\\s*[\\w.?]+\\.(${FIELD})\\b`),
  // a missing count made 0
  new RegExp(`\\.(${FIELD})\\s*\\?\\?\\s*0\\b`),
  // counts added up over a list
  new RegExp(`\\.reduce\\([^;]*\\.(${FIELD})\\b`),
];

function filesUnder(dir: string): string[] {
  return readdirSync(dir, { withFileTypes: true }).flatMap((entry) => {
    const at = path.join(dir, entry.name);
    if (entry.isDirectory()) return filesUnder(at);
    return /\.tsx?$/.test(entry.name) ? [at] : [];
  });
}

const FILES = [...filesUnder('src/web'), path.join('src', 'shared', 'kinds.ts')];

/** The lines of `file` that do arithmetic over a count, comments left out. */
function sumsIn(file: string): string[] {
  return readFileSync(file, 'utf8')
    .split('\n')
    .map((line, index) => ({ line, at: `${file}:${index + 1}` }))
    .filter(({ line }) => !/^\s*(\*|\/\/|\/\*)/.test(line))
    .filter(({ line }) => ARITHMETIC.some((pattern) => pattern.test(line)))
    .map(({ at }) => at);
}

const summing = FILES.flatMap(sumsIn).map((at) => at.split(path.sep).join('/'));

describe('no number about a comparison is worked out in the web', () => {
  it('finds the app’s files', () => {
    expect(FILES.length).toBeGreaterThan(100);
  });

  it('works none out: each number is shown as the engine counted it', () => {
    expect(summing).toEqual([]);
  });

  it.each([
    ['a sum', 'const n = counts.input + counts.formula;'],
    ['a difference', 'const n = total - counts.hardcoded;'],
    ['a count made 0', 'const n = counts.items ?? 0;'],
    ['a total over runs', 'const n = runs.reduce((sum, run) => sum + run.count, 0);'],
  ])('would find %s', (_what, line) => {
    expect(ARITHMETIC.some((pattern) => pattern.test(line))).toBe(true);
  });

  it.each([
    ['a count shown as it is', '<b>{counts.input}</b>'],
    ['a sign in a template', 'value: `+${counts.wordsAdded} / −${counts.wordsRemoved}`'],
    ['the length of a list', 'const shown = drivers.length - visible.length;'],
  ])('leaves %s alone', (_what, line) => {
    expect(ARITHMETIC.some((pattern) => pattern.test(line))).toBe(false);
  });
});
