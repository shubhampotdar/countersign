/**
 * The replaced-row fixture the web builds its replace view against
 * (tests/engine/fixtures/row-replace-edit): a starting point, a version that
 * replaced row 2 and one that edited it, and the conflicts the engine raises
 * both ways round, as JSON. This test holds the JSON to the engine, so the
 * fixture never drifts from what a merge gives; run it with
 * UPDATE_FIXTURES=1 to write the files again. The same conflict from the
 * command line:
 *
 *   npm run countersign -- merge base.xlsx edited.xlsx replaced.xlsx --out merged.xlsx --json
 */
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { format } from 'prettier';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { makeXlsx } from '../helpers';

const DIR = join(__dirname, 'fixtures/row-replace-edit');
const UPDATE = process.env.UPDATE_FIXTURES === '1';

async function versions(): Promise<Record<'base' | 'replaced' | 'edited', Buffer>> {
  const base = await makeXlsx({
    S: [
      ['Item', 'Amount'],
      ['Rent', 1000],
      ['Service charge', 120],
    ],
  });
  const replaced = (
    await applyEditsDetailed(base, [
      { kind: 'deleteRow', sheet: 'S', row: 2 },
      { kind: 'insertRow', sheet: 'S', row: 2 },
      { kind: 'set', sheet: 'S', addr: 'A2', input: 'Rent, indexed' },
      { kind: 'set', sheet: 'S', addr: 'B2', input: '1030' },
    ])
  ).buffer;
  const edited = (
    await applyEditsDetailed(base, [{ kind: 'set', sheet: 'S', addr: 'B2', input: '1100' }])
  ).buffer;
  return { base, replaced, edited };
}

/** A file of the fixture: written when updating, else read (the workbooks are built once and kept). */
function fixtureFile(name: string, made: Buffer): Buffer {
  const path = join(DIR, name);
  if (UPDATE || !existsSync(path)) {
    mkdirSync(DIR, { recursive: true });
    writeFileSync(path, made);
    return made;
  }
  return readFileSync(path);
}

describe('the replaced-row fixture', () => {
  it('holds the conflicts the engine raises, both ways round', async () => {
    const made = await versions();
    const files = {
      base: fixtureFile('base.xlsx', made.base),
      replaced: fixtureFile('replaced.xlsx', made.replaced),
      edited: fixtureFile('edited.xlsx', made.edited),
    };
    const [base, replaced, edited] = await Promise.all(
      [files.base, files.replaced, files.edited].map((file) => parseXlsx(file)),
    );
    const conflicts = {
      'the draft replaced row 2, Main edited it (main = edited.xlsx, draft = replaced.xlsx)':
        xlsxEngine.merge(base, edited, replaced, {}).conflicts,
      'Main replaced row 2, the draft edited it (main = replaced.xlsx, draft = edited.xlsx)':
        xlsxEngine.merge(base, replaced, edited, {}).conflicts,
    };
    const path = join(DIR, 'conflicts.json');
    // written as the repository formats JSON, compared as data
    if (UPDATE || !existsSync(path))
      writeFileSync(path, await format(JSON.stringify(conflicts), { parser: 'json' }));
    expect(JSON.parse(readFileSync(path, 'utf8'))).toEqual(JSON.parse(JSON.stringify(conflicts)));
    for (const list of Object.values(conflicts)) {
      expect(list.map((conflict) => conflict.kind)).toEqual(['row-replace-edit']);
      for (const option of list[0].options) expect(option.lines?.length).toBeGreaterThan(0);
    }
  });
});
