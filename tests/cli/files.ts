/**
 * What the command-line tests share: a folder of their own for the files
 * they make, versions made from the real fixtures with the engine's own
 * edits, and an Output that keeps what a command printed.
 */
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterAll } from 'vitest';
import type { Output } from '../../src/cli/main';
import {
  applyEdits,
  applyParagraphEdits,
  type CellEdit,
  type ParagraphEdit,
} from '../../src/engine';

export const REAL = join(__dirname, '../fixtures/real');

export function real(path: string): Buffer {
  return readFileSync(join(REAL, path));
}

/** A folder removed after the test file's tests. */
export function scratchFolder(): string {
  const folder = mkdtempSync(join(tmpdir(), 'countersign-cli-'));
  afterAll(() => rmSync(folder, { recursive: true, force: true }));
  return folder;
}

export function put(folder: string, name: string, bytes: Buffer | string): string {
  const path = join(folder, name);
  writeFileSync(path, bytes);
  return path;
}

export const workbook = (base: Buffer, edits: CellEdit[]): Promise<Buffer> =>
  applyEdits(base, edits);
export const document = (base: Buffer, edits: ParagraphEdit[]): Promise<Buffer> =>
  applyParagraphEdits(base, edits);

export interface Captured extends Output {
  stdout: string[];
  stderr: string[];
  /** everything printed, in one string per stream */
  text(): { out: string; err: string };
}

export function captured(cwd?: string): Captured {
  const stdout: string[] = [];
  const stderr: string[] = [];
  return {
    stdout,
    stderr,
    cwd,
    out: (line) => stdout.push(line),
    err: (line) => stderr.push(line),
    text: () => ({ out: stdout.join('\n'), err: stderr.join('\n') }),
  };
}
