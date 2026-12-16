/**
 * The summary line counts everything not carried, not the list it shows:
 * past its ceiling the self-check's list names the first MAX_NOT_CARRIED and
 * one line saying how many in all, and the summary said "41 changes not
 * carried" while that line said "100 in all" (the fourteenth review, minor 2).
 * The list now holds only real entries, the total beside it (notCarriedCount).
 * The self-check is wrapped here to give such a list: a merge with a hundred
 * places not carried is more than a test should build.
 */
import { afterEach, describe, expect, it, vi } from 'vitest';
import { makeFileCommands, runCli } from '../../src/cli/main';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { boundedNotCarried, MAX_NOT_CARRIED } from '../../src/engine/xlsx/selfcheck';
import { captured, put, real, scratchFolder } from './files';

const folder = scratchFolder();

afterEach(() => {
  vi.restoreAllMocks();
});

describe('a merge whose not-carried list is past its ceiling', () => {
  it('counts them all in the summary line, as the list’s last line does', async () => {
    const sentences = Array.from(
      { length: 100 },
      (_, i) => `The draft’s change to the place ${i} was not carried: the merged file has Main’s.`,
    );
    const shown = boundedNotCarried(sentences, []);
    expect(shown.length).toBe(MAX_NOT_CARRIED);
    const merge = xlsxEngine.merge.bind(xlsxEngine);
    vi.spyOn(xlsxEngine, 'merge').mockImplementation((...args) => {
      const result = merge(...args);
      const selfCheck = result.selfCheck.bind(result);
      return {
        ...result,
        selfCheck: (model) => ({ ...selfCheck(model), notCarried: shown, notCarriedCount: 100 }),
      };
    });
    const base = real('xlsx/DateFormatTests.xlsx');
    put(folder, 'base.xlsx', base);
    put(folder, 'main.xlsx', base);
    put(folder, 'draft.xlsx', base);
    const io = captured(folder);
    const code = await runCli(
      ['merge', 'base.xlsx', 'main.xlsx', 'draft.xlsx', '--out', 'merged.xlsx'],
      makeFileCommands(io),
      io,
    );
    const { out, err } = io.text();
    expect(code).toBe(0);
    expect(out).toMatch(/; 100 changes not carried, listed below\.$/);
    expect(err).toContain('  Not every place is listed: 100 in all.');
  });
});
