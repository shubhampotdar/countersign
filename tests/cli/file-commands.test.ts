/**
 * The file commands, run through `runCli` as the entry point runs them: what
 * each prints, what it writes, and its exit code.
 */
import { generateKeyPairSync } from 'node:crypto';
import { readFileSync, truncateSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it, vi } from 'vitest';
import { makeFileCommands, runCli, version } from '../../src/cli/main';
import { parseDocx, parseXlsx, signEvidence, stampPackage } from '../../src/engine';
import { captured, document, put, real, scratchFolder, workbook } from './files';

// whole workbooks recalculated, seconds each on a quiet machine: room for a loaded one
vi.setConfig({ testTimeout: 120_000 });

const folder = scratchFolder();

async function cli(argv: string[]): Promise<{ code: number; out: string; err: string }> {
  const io = captured(folder);
  const code = await runCli(argv, makeFileCommands(io), io);
  return { code, ...io.text() };
}

const base = real('xlsx/xlookup.xlsx');

describe('the entry point', () => {
  it('lists the commands with no command, and says its version', async () => {
    const listed = await cli([]);
    expect(listed.code).toBe(0);
    for (const name of ['diff', 'merge', 'verify-evidence', 'stamp'])
      expect(listed.out).toContain(name);
    const shown = await cli(['--version']);
    expect(shown.out).toBe(`countersign ${version()}`);
    expect(version()).toMatch(/^\d+\.\d+\.\d+/);
  });

  it('gives a command’s own help for help <command> and <command> --help', async () => {
    for (const argv of [
      ['help', 'merge'],
      ['merge', '--help'],
    ]) {
      const help = await cli(argv);
      expect(help.code).toBe(0);
      expect(help.out).toContain('Usage: countersign merge <base> <main> <draft> --out <file>');
    }
  });

  it('refuses a file larger than the media limit, 80 MB, before reading it', async () => {
    const big = join(folder, 'big.xlsx');
    writeFileSync(big, '');
    // sparse: nothing is written, the size is what is checked
    truncateSync(big, 80 * 1024 * 1024 + 1);
    const refused = await cli(['diff', big, put(folder, 'small.xlsx', base)]);
    expect(refused.code).toBe(3);
    expect(refused.err).toContain('the largest file this reads is 80 MB');
  });

  it('refuses an unknown command or option with exit code 2', async () => {
    expect((await cli(['difff', 'a', 'b'])).code).toBe(2);
    const option = await cli(['diff', '--colour', 'a.xlsx', 'b.xlsx']);
    expect(option.code).toBe(2);
    expect(option.err).toContain("Unknown option '--colour'");
  });
});

describe('diff', () => {
  it('finds no differences between a file and itself: exit 0', async () => {
    const path = put(folder, 'same.xlsx', base);
    const run = await cli(['diff', path, path]);
    expect(run.code).toBe(0);
    expect(run.out).toBe('Workbook: No changes');
  });

  it('prints each changed cell with its before and after, and rows inserted: exit 1', async () => {
    const after = await workbook(base, [
      { kind: 'set', sheet: 'Sheet1', addr: 'B5', input: '42' },
      // a row holding something: an empty one is not listed
      { kind: 'insertRow', sheet: 'Sheet1', row: 8 },
      { kind: 'set', sheet: 'Sheet1', addr: 'C8', input: 'New hire' },
    ]);
    put(folder, 'before.xlsx', base);
    put(folder, 'after.xlsx', after);
    // relative paths, read from the folder the command was started in
    const run = await cli(['diff', 'before.xlsx', 'after.xlsx']);
    expect(run.code).toBe(1);
    expect(run.out).toContain('Sheet “Sheet1”: changed (1 input)');
    expect(run.out).toContain('  Rows inserted: 8');
    expect(run.out).toContain('B5  input: 4390 → 42');
  });

  it('prints the engine’s diff as JSON with --json', async () => {
    const run = await cli(['diff', '--json', 'before.xlsx', 'after.xlsx']);
    const parsed = JSON.parse(run.out) as {
      kind: string;
      changed: boolean;
      diff: { counts: { input: number } };
    };
    expect(parsed).toMatchObject({ kind: 'xlsx', changed: true, diff: { counts: { input: 1 } } });
  });

  it('shows a document’s changes word by word, and the paragraphs inserted and deleted', async () => {
    const doc = real('docx/SampleDoc.docx');
    const edited = await document(doc, [
      { index: 4, text: 'This is the second page' },
      { index: 1, text: 'A paragraph added', op: 'insertAfter' },
      { index: 5, op: 'delete', text: '' },
    ]);
    const run = await cli(['diff', put(folder, 'a.docx', doc), put(folder, 'b.docx', edited)]);
    expect(run.code).toBe(1);
    expect(run.out).toContain('This is [-page-]{+the+} [-two-]{+second page+}');
    expect(run.out).toContain('Paragraph 3: inserted\n  {+A paragraph added+}');
    expect(run.out).toContain('Paragraph 6 as it was: deleted\n  [-It’s Arial Black in 16 point-]');
  });

  it('stops each list at --limit, and --all lists every change', async () => {
    const edits = Array.from({ length: 5 }, (_, i) => ({
      kind: 'set' as const,
      sheet: 'Sheet1',
      addr: `B${2 * i + 5}`,
      input: String(i + 1),
    }));
    const after = put(folder, 'five.xlsx', await workbook(base, edits));
    const limited = await cli(['diff', '--limit', '2', 'before.xlsx', after]);
    expect(limited.out).toContain('  … and 3 more (--all lists every one)');
    const all = await cli(['diff', '--all', '--limit', '2', 'before.xlsx', after]);
    expect(all.out).toContain('B13  input: ');
    expect((await cli(['diff', '--limit', '0', 'before.xlsx', after])).code).toBe(2);
  });

  it('cannot read a missing file, a file of neither kind, or a workbook against a document: exit 3', async () => {
    const missing = await cli(['diff', 'before.xlsx', 'nowhere.xlsx']);
    expect(missing).toMatchObject({
      code: 3,
      err: '“nowhere.xlsx” cannot be opened: there is no such file.',
    });
    const text = put(folder, 'notes.txt', 'just text');
    expect((await cli(['diff', text, text])).err).toContain('is neither a workbook');
    expect((await cli(['diff', 'before.xlsx', 'a.docx'])).err).toBe(
      'The two files are not the same kind: one is a workbook and the other a document.',
    );
    const damaged = put(folder, 'damaged.xlsx', base.subarray(0, 2000));
    expect((await cli(['diff', 'before.xlsx', damaged])).code).toBe(3);
  });

  it('wants two files: exit 2', async () => {
    const run = await cli(['diff', 'before.xlsx']);
    expect(run.code).toBe(2);
    expect(run.err).toContain('diff takes two files.');
  });
});

/** The base workbook with Sheet1's left page margin at `left`. */
async function margins(left: number): Promise<Buffer> {
  const zip = await JSZip.loadAsync(base);
  const path = 'xl/worksheets/sheet1.xml';
  const xml = (await zip.file(path)?.async('string')) ?? '';
  zip.file(path, xml.replace('<pageMargins left="0.7"', `<pageMargins left="${left}"`));
  return zip.generateAsync({ type: 'nodebuffer' });
}

describe('merge', () => {
  it('writes both sides’ changes and says what it checked: exit 0', async () => {
    const main = await workbook(base, [{ kind: 'set', sheet: 'Sheet1', addr: 'B6', input: '7' }]);
    const draft = await workbook(base, [{ kind: 'set', sheet: 'Sheet1', addr: 'B8', input: '9' }]);
    put(folder, 'base.xlsx', base);
    put(folder, 'main.xlsx', main);
    put(folder, 'draft.xlsx', draft);
    const run = await cli([
      'merge',
      'base.xlsx',
      'main.xlsx',
      'draft.xlsx',
      '--out',
      'merged.xlsx',
    ]);
    expect(run.code).toBe(0);
    expect(run.out).toBe(
      'Merged main.xlsx: 1 change from main, 1 from the draft, 0 decisions applied; written by patching main’s file.',
    );
    const merged = await parseXlsx(readFileSync(`${folder}/merged.xlsx`));
    const cells = merged.sheets[0].cells;
    expect([cells['6:2']?.value, cells['8:2']?.value]).toEqual([7, 9]);
  });

  it('writes nothing while a conflict is undecided, and lists it with its id and choices: exit 1', async () => {
    put(
      folder,
      'draft2.xlsx',
      await workbook(base, [{ kind: 'set', sheet: 'Sheet1', addr: 'B6', input: '8' }]),
    );
    const run = await cli([
      'merge',
      'base.xlsx',
      'main.xlsx',
      'draft2.xlsx',
      '-o',
      'conflicted.xlsx',
    ]);
    expect(run.code).toBe(1);
    expect(run.err).toContain('Not merged: 1 conflict to decide in main.xlsx.');
    expect(run.err).toContain('cell|Sheet1|6|2\n');
    expect(run.err).toContain('  main:  7\n  draft: 8\n  choices: main, draft');
    expect(() => readFileSync(`${folder}/conflicted.xlsx`)).toThrow();
  });

  it('applies a decision given with --resolve, or in a --resolutions file', async () => {
    const resolved = await cli([
      'merge',
      'base.xlsx',
      'main.xlsx',
      'draft2.xlsx',
      '-o',
      'resolved.xlsx',
      '--resolve',
      'cell|Sheet1|6|2=draft',
    ]);
    expect(resolved.code).toBe(0);
    expect(resolved.out).toContain('1 decision applied');
    expect(
      (await parseXlsx(readFileSync(`${folder}/resolved.xlsx`))).sheets[0].cells['6:2']?.value,
    ).toBe(8);

    put(folder, 'choices.json', JSON.stringify({ 'cell|Sheet1|6|2': 'main' }));
    const fromFile = await cli([
      'merge',
      'base.xlsx',
      'main.xlsx',
      'draft2.xlsx',
      '-o',
      'resolved2.xlsx',
      '--resolutions',
      'choices.json',
      '--json',
    ]);
    expect(fromFile.code).toBe(0);
    const outcome = JSON.parse(fromFile.out) as {
      written: boolean;
      conflicts: Array<{ decided?: string }>;
    };
    expect(outcome.written).toBe(true);
    expect(outcome.conflicts[0].decided).toBe('main');
    expect(
      (await parseXlsx(readFileSync(`${folder}/resolved2.xlsx`))).sheets[0].cells['6:2']?.value,
    ).toBe(7);
  });

  it('refuses a custom value the typed-value grammar does not take, saying what to type: exit 2', async () => {
    const run = await cli([
      'merge',
      'base.xlsx',
      'main.xlsx',
      'draft2.xlsx',
      '-o',
      'custom.xlsx',
      '--resolve',
      'cell|Sheet1|6|2=custom:3/4/2024',
    ]);
    expect(run.code).toBe(2);
    expect(run.err).toContain('could be 2024-03-04 or 2024-04-03, and a date is not guessed');
    expect(() => readFileSync(`${folder}/custom.xlsx`)).toThrow();
  });

  it('refuses a decision for a conflict the merge does not have, or a choice it does not offer: exit 2', async () => {
    const unknown = await cli([
      'merge',
      'base.xlsx',
      'main.xlsx',
      'draft2.xlsx',
      '-o',
      'x.xlsx',
      '--resolve',
      'cell|Sheet9|1|1=main',
    ]);
    expect(unknown.code).toBe(2);
    expect(unknown.err).toContain('there is no conflict “cell|Sheet9|1|1” in this merge');
    const choice = await cli([
      'merge',
      'base.xlsx',
      'main.xlsx',
      'draft2.xlsx',
      '-o',
      'x.xlsx',
      '--resolve',
      'cell|Sheet1|6|2=both',
    ]);
    expect(choice.code).toBe(2);
    expect(choice.err).toContain('offers main, draft');
    expect((await cli(['merge', 'base.xlsx', 'main.xlsx', 'draft2.xlsx'])).err).toContain('--out');
  });

  it('refuses a merge over the merge budget before any work, saying what to do: exit 3', async () => {
    // 150,001 formulas: each counts as two cells, 300,002, over the 300,000 a merge handles
    const rows = Array.from(
      { length: 150_001 },
      (_, i) => `<row r="${i + 1}"><c r="A${i + 1}"><f>1</f><v>1</v></c></row>`,
    ).join('');
    const zip = await JSZip.loadAsync(base);
    const path = 'xl/worksheets/sheet1.xml';
    const sheet = (await zip.file(path)?.async('string')) ?? '';
    zip.file(
      path,
      sheet.replace(
        /<sheetData>[\s\S]*<\/sheetData>|<sheetData\/>/,
        `<sheetData>${rows}</sheetData>`,
      ),
    );
    const big = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
    put(folder, 'big.xlsx', big);
    const run = await cli(['merge', 'big.xlsx', 'big.xlsx', 'big.xlsx', '-o', 'big-merged.xlsx']);
    expect(run.code).toBe(3);
    expect(run.err).toContain('too large to merge');
    expect(run.err).toContain(
      'The three can still be compared and reviewed; to merge them, make the draft’s changes in Excel on top of Main.',
    );
    expect(() => readFileSync(`${folder}/big-merged.xlsx`)).toThrow();
  });

  it('writes nothing when a patched merge cannot carry a draft’s change, and names it: exit 1', async () => {
    // page margins changed on both sides differently: Main's are kept, and the draft's would be lost
    put(folder, 'm-base.xlsx', base);
    put(folder, 'm-main.xlsx', await margins(0.5));
    put(folder, 'm-draft.xlsx', await margins(0.25));
    const argv = ['merge', 'm-base.xlsx', 'm-main.xlsx', 'm-draft.xlsx', '-o', 'm-merged.xlsx'];
    const run = await cli(argv);
    expect(run.code).toBe(1);
    expect(run.err).toContain('Not merged: the merged file would not hold everything.');
    expect(run.err).not.toContain('rebuilt');
    expect(run.err).toContain(
      'Lost: The draft’s change to the page margins on “Sheet1”, which Main also changed: Main’s is kept.',
    );
    expect((await cli([...argv, '--accept-losses'])).code).toBe(0);
  });

  it('merges documents paragraph by paragraph', async () => {
    const doc = real('docx/SampleDoc.docx');
    put(folder, 'base.docx', doc);
    put(folder, 'main.docx', await document(doc, [{ index: 1, text: 'This is the first page' }]));
    put(folder, 'draft.docx', await document(doc, [{ index: 4, text: 'This is the second page' }]));
    const run = await cli(['merge', 'base.docx', 'main.docx', 'draft.docx', '-o', 'merged.docx']);
    expect(run.code).toBe(0);
    const texts = (await parseDocx(readFileSync(`${folder}/merged.docx`))).blocks.map(
      (block) => block.text,
    );
    expect(texts).toContain('This is the first page');
    expect(texts).toContain('This is the second page');
  });
});

describe('verify-evidence', () => {
  const key = generateKeyPairSync('ed25519');
  const pem = key.publicKey.export({ type: 'spki', format: 'pem' }).toString();
  const privatePem = key.privateKey.export({ type: 'pkcs8', format: 'pem' }).toString();
  const pack = {
    format: 'countersign-evidence/1',
    changeRequest: { number: 12, title: 'Rent review', file: 'lease.docx' },
  };
  const signed = signEvidence(pack, privatePem);
  const keyPath = put(folder, 'instance.pem', pem);
  const packPath = put(folder, 'pack.json', JSON.stringify(signed));

  it('checks a pack against the instance’s key or its fingerprint: exit 0', async () => {
    const byKey = await cli(['verify-evidence', packPath, '--key', keyPath]);
    expect(byKey.code).toBe(0);
    expect(byKey.out).toBe(
      `The signature checks: signed by ${signed.signature.keyId}, and unchanged since.\nChange request #12 “Rent review”, lease.docx.`,
    );
    const byId = await cli([
      'verify-evidence',
      packPath,
      '--key-id',
      signed.signature.keyId,
      '--json',
    ]);
    expect(JSON.parse(byId.out)).toEqual({ ok: true, keyId: signed.signature.keyId });
  });

  it('says what is wrong with an altered, unsigned or foreign pack: exit 1', async () => {
    const altered = put(
      folder,
      'altered.json',
      JSON.stringify({ ...signed, changeRequest: { ...pack.changeRequest, number: 13 } }),
    );
    expect(await cli(['verify-evidence', altered, '--key', keyPath])).toMatchObject({ code: 1 });
    const unsigned = await cli([
      'verify-evidence',
      put(folder, 'unsigned.json', JSON.stringify(pack)),
      '--key-id',
      signed.signature.keyId,
    ]);
    expect(unsigned).toMatchObject({
      code: 1,
      out: 'The signature does not check. The evidence pack is not signed.',
    });
    const other = `sha256:${'0'.repeat(64)}`;
    const foreign = await cli(['verify-evidence', packPath, '--key-id', other]);
    expect(foreign.out).toContain(`was signed by key ${signed.signature.keyId}, not ${other}`);
    const notJson = await cli([
      'verify-evidence',
      put(folder, 'pack.txt', 'not json'),
      '--key',
      keyPath,
    ]);
    expect(notJson).toMatchObject({
      code: 1,
      out: 'The signature does not check. This is not an evidence pack: it is not JSON.',
    });
  });

  it('wants exactly one of --key and --key-id, and a key that is one: exit 2 or 3', async () => {
    expect((await cli(['verify-evidence', packPath])).code).toBe(2);
    expect(
      (
        await cli([
          'verify-evidence',
          packPath,
          '--key',
          keyPath,
          '--key-id',
          signed.signature.keyId,
        ])
      ).code,
    ).toBe(2);
    expect((await cli(['verify-evidence', packPath, '--key-id', 'sha256:abc'])).code).toBe(2);
    expect((await cli(['verify-evidence', packPath, '--key', packPath])).code).toBe(3);
  });
});

describe('stamp', () => {
  const stamp = {
    versionId: 3,
    fileId: 7,
    fileName: 'lease.docx',
    label: 'Main version 3 (Sent to tenant)',
    sha256: 'a'.repeat(64),
    downloadedAt: '2026-12-01T09:30:00Z',
    downloadedBy: 'Priya',
  };

  it('shows a copy’s stamp, and checks it with the instance’s stamp key', async () => {
    const copy = put(
      folder,
      'copy.docx',
      await stampPackage(real('docx/SampleDoc.docx'), stamp, { secret: 'stamp-key' }),
    );
    const shown = await cli(['stamp', copy]);
    expect(shown.code).toBe(0);
    expect(shown.out).toContain('Version:     Main version 3 (Sent to tenant) (version 3)');
    expect(shown.out).toContain('Downloaded:  2026-12-01T09:30:00Z by Priya');
    expect(shown.out).toContain('Stamp:       not checked');
    const checked = await cli([
      'stamp',
      copy,
      '--key-file',
      put(folder, 'stamp.key', 'stamp-key\n'),
      '--json',
    ]);
    expect(checked.code).toBe(0);
    expect(JSON.parse(checked.out)).toMatchObject({ versionId: 3, fileId: 7, verified: true });
    const wrong = await cli(['stamp', copy, '--key-file', put(folder, 'other.key', 'another-key')]);
    expect(wrong.code).toBe(1);
    expect(wrong.out).toContain('does not check');
  });

  it('says a file has no stamp: exit 1', async () => {
    const run = await cli(['stamp', put(folder, 'plain.xlsx', base)]);
    expect(run.code).toBe(1);
    expect(run.out).toContain('has no version stamp');
  });
});
