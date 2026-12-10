/**
 * Writing the output keeps the target's mode, and refuses a target the user
 * cannot write (review 7, minor 9). Before, the rename replaced a read-only
 * file and a file of mode 600 came back 644.
 */
import { chmodSync, readFileSync, statSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { writeOutput } from '../../src/cli/io';
import { captured, put, scratchFolder } from './files';

const folder = scratchFolder();
const mode = (path: string): number => statSync(path).mode & 0o777;

describe('writing the output', () => {
  it('keeps the mode of the file it replaces', async () => {
    const target = put(folder, 'private.xlsx', 'old');
    chmodSync(target, 0o600);
    await writeOutput(captured(folder), target, Buffer.from('new'));
    expect(readFileSync(target, 'utf8')).toBe('new');
    expect(mode(target)).toBe(0o600);
  });

  it('refuses a file it may not write, and leaves it as it was', async () => {
    const target = put(folder, 'locked.xlsx', 'old');
    chmodSync(target, 0o444);
    await expect(writeOutput(captured(folder), target, Buffer.from('new'))).rejects.toThrow(
      /cannot be written: permission denied/,
    );
    expect(readFileSync(target, 'utf8')).toBe('old');
    chmodSync(target, 0o644);
  });
});
