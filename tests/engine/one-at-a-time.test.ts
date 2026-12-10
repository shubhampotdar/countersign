/**
 * The engine's operations that read or write a file take turns: each is held
 * to a memory budget on the costliest file the limits accept, and run side by
 * side (a caller's Promise.all over three versions, two requests at once)
 * their peaks would add up. Every such operation waits for the one before it.
 */
import { describe, expect, it } from 'vitest';
import { oneAtATime } from '../../src/engine/common/one-at-a-time';
import { docxEngine } from '../../src/engine/docx/engine';
import { parseDocx } from '../../src/engine/docx/parse';
import { redlineDocx } from '../../src/engine/docx/redline';
import { applyParagraphEdits } from '../../src/engine/docx/write';
import { readStamp, stampPackage } from '../../src/engine/stamp';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import {
  applyEdits,
  applyEditsDetailed,
  recalcXlsx,
  recalcXlsxDetailed,
} from '../../src/engine/xlsx/write';
import { documentParts, workbookParts, worksheet } from './builders/packages';
import { buildZip } from './builders/zip';

/** A promise and the function that settles it. */
function gate(): { opened: Promise<void>; open: () => void } {
  const settles: Array<() => void> = [];
  const opened = new Promise<void>((resolve) => settles.push(resolve));
  return { opened, open: () => settles.forEach((settle) => settle()) };
}

/** Whether `promise` has settled once everything already queued has run. */
async function settled(promise: Promise<unknown>): Promise<boolean> {
  let done = false;
  promise.then(
    () => (done = true),
    () => (done = true),
  );
  await new Promise((resolve) => setTimeout(resolve, 20));
  return done;
}

describe('oneAtATime', () => {
  it('runs operations in the order they were called, each after the last has settled', async () => {
    const steps: string[] = [];
    const operation = (name: string) => async (): Promise<string> => {
      steps.push(`${name} starts`);
      await new Promise((resolve) => setTimeout(resolve, 5));
      steps.push(`${name} ends`);
      return name;
    };
    const results = await Promise.all(['a', 'b', 'c'].map((name) => oneAtATime(operation(name))));
    expect(results).toEqual(['a', 'b', 'c']);
    expect(steps).toEqual(['a starts', 'a ends', 'b starts', 'b ends', 'c starts', 'c ends']);
  });

  it('goes on after an operation fails, which its caller sees', async () => {
    const failed = oneAtATime(() => Promise.reject(new Error('damaged')));
    const next = oneAtATime(async () => 'read');
    await expect(failed).rejects.toThrow('damaged');
    await expect(next).resolves.toBe('read');
  });

  it('runs an operation called from inside another at once, as part of it', async () => {
    const outer = oneAtATime(async () => `outer of ${await oneAtATime(async () => 'inner')}`);
    await expect(outer).resolves.toBe('outer of inner');
  });
});

const BOOK = buildZip(
  workbookParts([
    worksheet(
      '<sheetData><row r="1"><c r="A1"><v>2</v></c><c r="B1"><f>A1*10</f><v>20</v></c></row></sheetData>',
    ),
  ]),
);
const DOCUMENT = buildZip(documentParts('<w:p><w:r><w:t>Rent is due monthly.</w:t></w:r></w:p>'));
const STAMP = {
  versionId: 1,
  fileId: 2,
  fileName: 'a.docx',
  label: 'v1',
  sha256: 'ab',
  downloadedAt: '2026-12-10',
};

/** Every operation of the engine that reads or writes a file, from what it is given. */
const OPERATIONS: Record<string, () => Promise<() => Promise<unknown>>> = {
  parseXlsx: async () => () => parseXlsx(BOOK),
  parseDocx: async () => () => parseDocx(DOCUMENT),
  applyEdits: async () => () =>
    applyEdits(BOOK, [{ kind: 'set', sheet: 'S1', addr: 'A1', input: '3' }]),
  applyEditsDetailed: async () => () =>
    applyEditsDetailed(BOOK, [{ kind: 'set', sheet: 'S1', addr: 'A1', input: '3' }]),
  recalcXlsx: async () => () => recalcXlsx(BOOK),
  recalcXlsxDetailed: async () => () => recalcXlsxDetailed(BOOK),
  applyParagraphEdits: async () => () =>
    applyParagraphEdits(DOCUMENT, [{ index: 0, text: 'Rent is due.' }]),
  redlineDocx: async () => () =>
    redlineDocx(DOCUMENT, DOCUMENT, 'Reviewer', new Date('2026-12-10')),
  stampPackage: async () => () => stampPackage(DOCUMENT, STAMP),
  readStamp: async () => () => readStamp(DOCUMENT),
  'a workbook merge’s write': async () => {
    const model = await parseXlsx(BOOK);
    const merged = xlsxEngine.merge(model, model, model, {});
    return () => merged.write({ base: BOOK, main: BOOK, branch: BOOK });
  },
  'a document merge’s write': async () => {
    const model = await parseDocx(DOCUMENT);
    const merged = docxEngine.merge(model, model, model, {});
    return () => merged.write({ base: DOCUMENT, main: DOCUMENT, branch: DOCUMENT });
  },
};

describe('the engine’s operations', () => {
  for (const [name, prepare] of Object.entries(OPERATIONS)) {
    it(`${name} waits for an operation already running`, async () => {
      const operation = await prepare();
      const { opened, open } = gate();
      const running = oneAtATime(() => opened);
      const waiting = operation();
      expect(await settled(waiting)).toBe(false);
      open();
      await running;
      await expect(waiting).resolves.toBeDefined();
    });
  }
});
