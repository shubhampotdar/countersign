/**
 * One table of the kinds of file Countersign keeps (src/engine/common/file-kinds.ts),
 * and no other list in the tree. Round 11 found the real-file tests choosing
 * workbooks by `.xlsx`, so a macro workbook (.xlsm) was silently never
 * tested; the same kind of list sat in the sweeps, the uploads and the
 * downloads. Every place that decides a file's kind by its name now asks the
 * table, and this test finds any that does not.
 */
import { readdirSync, readFileSync, statSync } from 'node:fs';
import { join, relative } from 'node:path';
import { describe, expect, it } from 'vitest';
import {
  FILE_KINDS,
  acceptFor,
  isKind,
  kindFromName,
  mimeOf,
} from '../../src/engine/common/file-kinds';

const ROOT = join(__dirname, '../..');
const SEARCHED = ['src', 'scripts', 'tests', 'benchmarks'];
const TABLE = 'src/engine/common/file-kinds.ts';

/**
 * A name read for its kind outside the table: an extension tested at the end of
 * a name, an upload's accept list, an extension compared, a MIME type chosen
 * by kind. A file name written out in full ("Model.xlsx") is not one.
 */
const OWN_LIST = [
  /\.endsWith\(\s*['"`]\.(?:xlsx|xlsm|docx)['"`]\s*\)/,
  /\.endsWith\(\s*`\.\$\{\w+\}`\s*\)/,
  /accept=\{?\s*['"`][^'"`]*\.(?:xlsx|docx)/,
  /accept=\{[^}]*['"`]\.(?:xlsx|docx)['"`]/,
  /ext(?:ension)?\s*===\s*['"`](?:xlsx|xlsm|docx)['"`]/,
  /\\\.(?:xls\[xm\]|xlsx|xlsm|docx)\$/,
  /\\\.\((?:\?:)?(?:xlsx|xlsm|docx)\|/,
  /['"`]\.xlsx,\.docx['"`]/,
];

/**
 * Files of the other tracks still on their own list, each to come off as it
 * moves to the table (told to the server and web tracks, round 11). The test
 * fails when one here no longer has its own list, so the list only shrinks.
 */
const PENDING: Record<string, string> = {};

function sourceFiles(dir: string): string[] {
  const out: string[] = [];
  for (const name of readdirSync(dir)) {
    if (name === 'node_modules' || name === 'fixtures' || name.startsWith('.')) continue;
    const path = join(dir, name);
    if (statSync(path).isDirectory()) out.push(...sourceFiles(path));
    else if (/\.(?:ts|tsx|mts|cts|js|mjs)$/.test(name)) out.push(path);
  }
  return out;
}

/** Each file outside the table with a line deciding a kind by name, and its first such line. */
function ownLists(): Map<string, string> {
  const found = new Map<string, string>();
  for (const top of SEARCHED)
    for (const path of sourceFiles(join(ROOT, top))) {
      const file = relative(ROOT, path).replaceAll('\\', '/');
      if (file === TABLE || file === 'tests/engine/file-kinds.test.ts') continue;
      const line = readFileSync(path, 'utf8')
        .split('\n')
        .find((text) => OWN_LIST.some((pattern) => pattern.test(text)));
      if (line) found.set(file, line.trim());
    }
  return found;
}

describe('the kinds of file, by name', () => {
  it('a macro workbook is a workbook, in any case of its extension', () => {
    expect(kindFromName('Model.xlsx')).toBe('xlsx');
    expect(kindFromName('Model.XLSM')).toBe('xlsx');
    expect(kindFromName('Memo.docx')).toBe('docx');
    expect(kindFromName('Model.xls')).toBeNull();
    expect(kindFromName('Memo.docm')).toBeNull();
    expect(kindFromName('no extension')).toBeNull();
    expect(isKind('a.xlsm', 'xlsx')).toBe(true);
    expect(isKind('a.xlsm', 'docx')).toBe(false);
  });

  it('downloads a macro workbook with its own media type', () => {
    expect(mimeOf('Model.xlsm', 'xlsx')).toBe('application/vnd.ms-excel.sheet.macroEnabled.12');
    expect(mimeOf('Model.xlsx', 'xlsx')).toBe(FILE_KINDS.xlsx.mime.xlsx);
    expect(mimeOf('a stored blob', 'docx')).toBe(FILE_KINDS.docx.mime.docx);
  });

  it('accepts every extension of a kind in an upload', () => {
    expect(acceptFor('xlsx')).toBe('.xlsx,.xlsm');
    expect(acceptFor()).toBe('.xlsx,.xlsm,.docx');
  });

  it('is decided from the table everywhere in the tree', () => {
    const found = ownLists();
    const unlisted = [...found].filter(([file]) => !(file in PENDING));
    expect(unlisted.map(([file, line]) => `${file}: ${line}`)).toEqual([]);
    // a pending file that moved to the table comes off the list
    const moved = Object.keys(PENDING).filter((file) => !found.has(file));
    expect(moved).toEqual([]);
  });
});
