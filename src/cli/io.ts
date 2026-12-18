/**
 * What every file command shares: where it writes, its exit codes, its
 * argument parsing, and reading and writing the files it is given.
 */
import { randomBytes } from 'node:crypto';
import { constants } from 'node:fs';
import { access, chmod, readFile, rename, rm, stat, writeFile } from 'node:fs/promises';
import { basename, dirname, isAbsolute, join, resolve } from 'node:path';
import { parseArgs, type ParseArgsConfig } from 'node:util';
import {
  DEFAULT_LIMITS,
  EngineLimitError,
  InvalidEditError,
  InvalidFileError,
  kindFromName,
  type FileKind,
} from '../engine';

/** Where a command writes: its result, and what it has to say about it. */
export interface Output {
  out(line: string): void;
  err(line: string): void;
  /** the folder relative paths are read from; the shell's own when absent */
  cwd?: string;
}

export const terminal: Output = {
  out: (line) => process.stdout.write(`${line}\n`),
  err: (line) => process.stderr.write(`${line}\n`),
};

export const EXIT = {
  /** done: no differences, a clean merge written, a signature or stamp that checks */
  OK: 0,
  /** done, with a finding: differences, conflicts left, a check that failed */
  FOUND: 1,
  /** the command was not used right */
  USAGE: 2,
  /** a file could not be read or written */
  FILE: 3,
} as const;

/** A problem that ends a command with an exit code and one message. */
export class CliError extends Error {
  constructor(
    message: string,
    readonly code: number,
  ) {
    super(message);
  }
}

export function usageError(message: string, usage: string): CliError {
  return new CliError(`${message}\n${usage}`, EXIT.USAGE);
}

/**
 * The folder relative paths are read from. `npm run countersign` runs in the
 * package's own folder and says where it was started in INIT_CWD, so a path
 * given there still means what it meant to the person (or Git) who gave it.
 * INIT_CWD is trusted only under that script: another npm script's would be stale.
 */
function baseFolder(io: Output): string {
  if (io.cwd !== undefined) return io.cwd;
  const npm = process.env.npm_lifecycle_event === 'countersign' ? process.env.INIT_CWD : undefined;
  return npm ?? process.cwd();
}

export function pathOf(io: Output, path: string): string {
  return isAbsolute(path) ? path : resolve(baseFolder(io), path);
}

/** A file's bytes, refused before reading when it is larger than any file the engine reads. */
export async function readInput(
  io: Output,
  path: string,
  limit = DEFAULT_LIMITS.uncompressedBytes,
): Promise<Buffer> {
  const full = pathOf(io, path);
  let size: number;
  try {
    const info = await stat(full);
    if (!info.isFile()) throw new CliError(`“${path}” is not a file.`, EXIT.FILE);
    size = info.size;
  } catch (error) {
    if (error instanceof CliError) throw error;
    throw new CliError(`“${path}” cannot be opened: ${reason(error)}`, EXIT.FILE);
  }
  if (size > limit)
    throw new CliError(
      `“${path}” is ${megabytes(size)}; the largest file this reads is ${megabytes(limit)}.`,
      EXIT.FILE,
    );
  try {
    return await readFile(full);
  } catch (error) {
    throw new CliError(`“${path}” cannot be read: ${reason(error)}`, EXIT.FILE);
  }
}

/**
 * Write a file whole or not at all: the bytes go to a temporary file beside
 * it, renamed into place once written (a rename within a folder replaces the
 * file in one step). A write that fails part way (a full disk) leaves the
 * file as it was, which a Git merge driver's %A must be. A file already
 * there keeps its mode, and one the user may not write is refused rather
 * than replaced.
 */
export async function writeOutput(io: Output, path: string, bytes: Buffer): Promise<void> {
  const target = pathOf(io, path);
  const temporary = join(
    dirname(target),
    `.${basename(target)}.${randomBytes(6).toString('hex')}.countersign-partial`,
  );
  let mode: number | undefined;
  try {
    mode = (await stat(target)).mode & 0o7777;
    await access(target, constants.W_OK);
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code !== 'ENOENT')
      throw new CliError(`“${path}” cannot be written: ${reason(error)}`, EXIT.FILE);
  }
  try {
    await writeFile(temporary, bytes, { flag: 'wx' });
    if (mode !== undefined) await chmod(temporary, mode);
    await rename(temporary, target);
  } catch (error) {
    await rm(temporary, { force: true }).catch(() => undefined);
    throw new CliError(`“${path}” cannot be written: ${reason(error)}`, EXIT.FILE);
  }
}

function megabytes(bytes: number): string {
  return `${Math.ceil(bytes / (1024 * 1024)).toLocaleString('en-US')} MB`;
}

function reason(error: unknown): string {
  const code = (error as NodeJS.ErrnoException | undefined)?.code;
  if (code === 'ENOENT') return 'there is no such file.';
  if (code === 'EACCES' || code === 'EPERM') return 'permission denied.';
  if (code === 'EISDIR') return 'it is a folder.';
  return error instanceof Error ? error.message : String(error);
}

/**
 * The kind of a file: from its name, else from what the package holds (Git
 * hands a merge driver temporary files with no extension).
 */
export function kindOf(name: string, bytes: Buffer): FileKind | null {
  const named = kindFromName(name);
  if (named) return named;
  // the zip's directory names its entries uncompressed
  if (bytes.includes('xl/workbook.xml')) return 'xlsx';
  if (bytes.includes('word/document.xml')) return 'docx';
  return null;
}

/** Arguments parsed with node:util, with a parse failure turned into a usage error. */
export function parse<T extends NonNullable<ParseArgsConfig['options']>>(
  argv: string[],
  options: T,
  usage: string,
): ReturnType<
  typeof parseArgs<{ args: string[]; options: T; allowPositionals: true; strict: true }>
> {
  try {
    return parseArgs({ args: argv, options, allowPositionals: true, strict: true });
  } catch (error) {
    throw usageError(error instanceof Error ? error.message : String(error), usage);
  }
}

/**
 * Run a command's body, turning what it throws into a message and an exit
 * code: a CliError as it says, a file the engine cannot read as EXIT.FILE.
 */
export async function guarded(io: Output, body: () => Promise<number>): Promise<number> {
  try {
    return await body();
  } catch (error) {
    if (error instanceof CliError) {
      io.err(error.message);
      return error.code;
    }
    if (error instanceof InvalidFileError || error instanceof EngineLimitError) {
      io.err(error.message);
      return EXIT.FILE;
    }
    // a value given on the command line that the engine refuses (custom:3/4/2024): the
    // message says what to type instead
    if (error instanceof InvalidEditError) {
      io.err(error.message);
      return EXIT.USAGE;
    }
    throw error;
  }
}

/** Print the help text when asked for; true when it was. */
export function helped(io: Output, argv: string[], help: string): boolean {
  if (!argv.includes('--help') && !argv.includes('-h')) return false;
  for (const line of help.split('\n')) io.out(line);
  return true;
}

/** A sheet's key column, as `--key` names it: the sheet, in any letters, and the column (1-based). */
export interface RowKeyOption {
  sheet: string;
  column: number;
}

/**
 * The columns `--key` names rows to be matched by, one per sheet:
 * `Sheet!B`, `'Sheet name'!B` or `Sheet!2`, the column as in the earlier
 * version (the starting point, in a merge).
 */
export function parseRowKeys(given: readonly string[], usage: string): RowKeyOption[] {
  const out: RowKeyOption[] = [];
  for (const text of given) {
    const at = text.lastIndexOf('!');
    const rawSheet = at > 0 ? text.slice(0, at) : '';
    const rawColumn = at > 0 ? text.slice(at + 1).trim() : '';
    const sheet = /^'.*'$/.test(rawSheet) ? rawSheet.slice(1, -1).replaceAll("''", "'") : rawSheet;
    let column = 0;
    if (/^[A-Za-z]{1,3}$/.test(rawColumn))
      for (const letter of rawColumn.toUpperCase())
        column = column * 26 + letter.charCodeAt(0) - 64;
    else if (/^\d+$/.test(rawColumn)) column = Number(rawColumn);
    if (!sheet || column < 1 || column > 16_384)
      throw usageError(
        `--key takes a sheet and a column, as Sheet!B or 'My sheet'!B; “${text}” is not one.`,
        usage,
      );
    if (out.some((one) => one.sheet.toLowerCase() === sheet.toLowerCase()))
      throw usageError(`--key names the sheet “${sheet}” twice: one key column per sheet.`, usage);
    out.push({ sheet, column });
  }
  return out;
}
