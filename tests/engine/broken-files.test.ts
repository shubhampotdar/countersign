/**
 * The validator against a folder of broken files (guard D of the fifth
 * review): each fault in builders/broken-files.ts is caught, and the sound
 * files they start from have none. The review's v01 probe found 21 of 22 such
 * faults missed.
 */
import { describe, expect, it } from 'vitest';
import { validatePackage } from '../../src/engine/common/validate';
import { brokenFiles, soundDocument, soundTwoSheets, soundWorkbook } from './builders/broken-files';

const messages = (file: Buffer): string[] =>
  validatePackage(file, { cells: true }).map((problem) => `${problem.where}: ${problem.message}`);

describe('the validator', () => {
  it('finds nothing in the sound files the broken ones start from', () => {
    expect(messages(soundWorkbook())).toEqual([]);
    expect(messages(soundTwoSheets())).toEqual([]);
    expect(messages(soundDocument())).toEqual([]);
  });

  it('catches every fault in the folder of broken files', async () => {
    const missed: string[] = [];
    for (const { fault, file, found } of await brokenFiles()) {
      const said = messages(file);
      if (!said.some((message) => message.includes(found)))
        missed.push(`${fault}: ${JSON.stringify(said)}`);
    }
    expect(missed).toEqual([]);
  });
});
