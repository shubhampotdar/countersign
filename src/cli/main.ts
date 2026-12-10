/**
 * The command line's file commands (D26, seam 5): `diff`, `merge`,
 * `verify-evidence` and `stamp`. They read and write files only, with no
 * server and no data folder; nothing under src/cli imports the server.
 * src/cli/bin.ts passes these and the operator commands to `runCli`.
 *
 * Exit codes, the same for every command:
 *   0  done: no differences, a clean merge written, a signature or stamp that checks
 *   1  done, with a finding: differences, conflicts left, a check that failed
 *   2  the command was not used right (unknown command, missing or extra arguments)
 *   3  a file could not be read or written (missing, damaged, too large, not a workbook or document)
 */
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { diffCommand } from './diff';
import { mergeCommand } from './merge';
import { stampCommand } from './stamp';
import { type Output, terminal } from './io';
import { verifyEvidenceCommand } from './verify-evidence';

export { EXIT, type Output } from './io';

/** A command of the command line; `src/server/cli.ts` exports the same shape. */
export interface Command {
  /** one line for the list of commands */
  summary: string;
  run(argv: string[]): Promise<number>;
}

/** The file commands, writing to `io` (the terminal unless a test gives its own). */
export function makeFileCommands(io: Output = terminal): Record<string, Command> {
  return {
    diff: diffCommand(io),
    merge: mergeCommand(io),
    'verify-evidence': verifyEvidenceCommand(io),
    stamp: stampCommand(io),
  };
}

export const fileCommands: Record<string, Command> = makeFileCommands();

/** The version in package.json, read once when asked for. */
export function version(): string {
  const here = dirname(fileURLToPath(import.meta.url));
  const pkg = JSON.parse(readFileSync(join(here, '../../package.json'), 'utf8')) as {
    version?: string;
  };
  return pkg.version ?? 'unknown';
}

function commandList(commands: Record<string, Command>): string[] {
  const names = Object.keys(commands);
  const width = Math.max(...names.map((name) => name.length));
  return [
    'Usage: countersign <command> [arguments]',
    '',
    'Commands:',
    ...names.map((name) => `  ${name.padEnd(width)}  ${commands[name].summary}`),
    '',
    'Run "countersign <command> --help" for a command’s arguments, "countersign --version" for the version.',
  ];
}

/**
 * Run one command line: the command named first, with the rest of the
 * arguments. With no command, or `help`, `--help` or `-h`, list the commands;
 * `help <command>` is `<command> --help`. Returns the exit code.
 */
export async function runCli(
  argv: string[],
  commands: Record<string, Command>,
  io: Output = terminal,
): Promise<number> {
  const [name, ...rest] = argv;
  if (name === '--version' || name === '-v') {
    io.out(`countersign ${version()}`);
    return 0;
  }
  if (name === undefined || name === 'help' || name === '--help' || name === '-h') {
    const topic = name === 'help' ? rest[0] : undefined;
    if (topic !== undefined && Object.hasOwn(commands, topic))
      return commands[topic].run(['--help']);
    for (const line of commandList(commands)) io.out(line);
    if (topic === undefined) return 0;
    io.err(`Unknown command “${topic}”.`);
    return 2;
  }
  if (!Object.hasOwn(commands, name)) {
    io.err(`Unknown command “${name}”.`);
    for (const line of commandList(commands)) io.err(line);
    return 2;
  }
  return commands[name].run(rest);
}
