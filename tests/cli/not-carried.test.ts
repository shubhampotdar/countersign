/**
 * What the merged file, read back, does not carry of a side's changes (the
 * self-check's `notCarried`) is shown by the command line as the server
 * shows it: every place in the text output, the list in --json, and its
 * count in the summary line. It does not stop the merge: the exit code stays 0.
 */
import { describe, expect, it } from 'vitest';
import { makeFileCommands, runCli } from '../../src/cli/main';
import JSZip from 'jszip';
import { captured, put, real, scratchFolder } from './files';

const folder = scratchFolder();

async function cli(argv: string[]): Promise<{ code: number; out: string; err: string }> {
  const io = captured(folder);
  const code = await runCli(argv, makeFileCommands(io), io);
  return { code, ...io.text() };
}

/** The draft's number format the merged file cannot hold: a place not carried. */
async function files(): Promise<void> {
  const base = real('xlsx/DateFormatTests.xlsx');
  // the draft renumbers its first number format: its cells now name one the file does not define
  const zip = await JSZip.loadAsync(base);
  const styles = (await zip.file('xl/styles.xml')?.async('string')) ?? '';
  zip.file(
    'xl/styles.xml',
    styles.replace(
      /(<numFmt\b[^>]*\bnumFmtId=")(\d+)"/,
      (_, lead: string, id: string) => `${lead}${Number(id) + 1}"`,
    ),
  );
  const draft = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
  put(folder, 'base.xlsx', base);
  put(folder, 'main.xlsx', base);
  put(folder, 'draft.xlsx', draft);
}

const MERGE = ['merge', 'base.xlsx', 'main.xlsx', 'draft.xlsx', '--out', 'merged.xlsx'];

describe('a merge that does not carry everything a side changed', () => {
  it('lists every place in the text output and counts them in the summary line: exit 0', async () => {
    await files();
    const run = await cli([...MERGE, '--accept-losses']);
    expect(run.code).toBe(0);
    expect(run.out).toMatch(/; \d+ change(s)? not carried, listed below\.$/);
    const listed = run.err
      .split('\n')
      .filter((line) => line.startsWith('  Not carried: '))
      .map((line) => line.slice('  Not carried: '.length));
    expect(listed.length).toBeGreaterThan(0);
    expect(listed).toContainEqual(
      expect.stringMatching(/^The draft’s .*Tests!C2 .* was not carried\.$/),
    );
    // every thing counted, listed or not (the engine's notCarriedCount)
    const count = Number(/; (\d+) change/.exec(run.out)?.[1]);
    expect(count).toBeGreaterThanOrEqual(listed.length);
    const json = await cli([...MERGE, '--accept-losses', '--json']);
    expect((JSON.parse(json.out) as { notCarriedCount?: number }).notCarriedCount).toBe(count);
  });

  it('puts the list in the JSON output', async () => {
    await files();
    const run = await cli([...MERGE, '--accept-losses', '--json']);
    expect(run.code).toBe(0);
    const outcome = JSON.parse(run.out) as { notCarried?: string[]; written: boolean };
    expect(outcome.written).toBe(true);
    expect(outcome.notCarried).toContainEqual(
      expect.stringMatching(/^The draft’s .*Tests!C2 .* was not carried\.$/),
    );
  });
});
