/**
 * The operator commands of `countersign` (D26), for whoever runs the server:
 *
 *   countersign serve                          run the server
 *   countersign migrate                        bring the database up to date, and say so
 *   countersign user list                      everyone, with their address and role
 *   countersign user create <email> <name> [--admin]
 *                                              an account, and a link to set its password
 *   countersign user reset-password <email>    end their sessions and tokens, and a link
 *                                              to set a new password
 *   countersign user sign-out <email>          end their sessions and tokens
 *   countersign user set-role <email> <admin|member>
 *
 * They read the same settings as the server (COUNTERSIGN_DATA above all). A
 * link is printed for the operator to pass on, since the server sends no
 * email yet; it works once, for 24 hours, and goes to COUNTERSIGN_BASE_URL.
 * The file commands (diff, merge, stamp, verify-evidence) are the command
 * line's own (src/cli); src/cli/bin.ts puts both sets together.
 */
import { existsSync } from 'node:fs';
import { SERVER_COMMAND_SUMMARIES, type ServerCommandName } from './cli-summaries';
import path from 'node:path';
import { parseArgs } from 'node:util';
import type { z } from 'zod';
import { Email, PersonName } from '../shared/api/common';
import { fieldIssues } from '../shared/api/issues';
import { InstanceRole } from '../shared/api/identity';
import { createUser, endUserAccess, resetPasswordLink, setUserRole } from './auth/admin';
import { COMMAND_LINE } from './auth/audit';
import type { IdentityCore } from './auth/core';
import { appOrigin, type Config } from './config';
import { Db } from './db';
import { HttpError } from './errors';
import {
  databaseProblem,
  dataFolderOrFail,
  serve,
  servicesOrFail,
  settingsOrFail,
  StartupError,
} from './serve';
import { createLogger } from './log';
import { backup, BackupError, restore } from './backup';

/** A command of the command line; the same shape as `Command` in src/cli/main.ts (seam 5). */
export interface Command {
  summary: string;
  run(argv: string[]): Promise<number>;
}

/** Exit codes: done, failed, and the command was not used right. */
const OK = 0;
const FAILED = 1;
const USAGE = 2;

export interface Output {
  out(line: string): void;
  err(line: string): void;
}

const terminal: Output = {
  out: (line) => process.stdout.write(`${line}\n`),
  err: (line) => process.stderr.write(`${line}\n`),
};

const CANNOT_OPEN = 'The data cannot be opened:';

/**
 * Open the database and the identity core with the server's settings, run
 * `work`, close. Only `serve` and `migrate` make a database: a data folder
 * without one is named, so a mistyped COUNTERSIGN_DATA is not taken for a new
 * instance. The demo has no accounts to manage.
 */
async function withIdentity(
  io: Output,
  work: (identity: IdentityCore, config: Config) => Promise<number> | number,
): Promise<number> {
  let config: Config;
  let services;
  try {
    config = settingsOrFail();
    if (config.demo) {
      io.err(
        'The demo has no accounts: these commands work on a real instance, with COUNTERSIGN_DEMO unset.',
      );
      return FAILED;
    }
    if (!existsSync(config.databaseFile)) {
      io.err(
        `There is no database in ${config.dataDir}. Check COUNTERSIGN_DATA; \`countersign migrate\` or \`countersign serve\` makes a new one.`,
      );
      return FAILED;
    }
    // the operator commands do no engine work worth a pool of workers
    services = servicesOrFail(config, createLogger('warn'), CANNOT_OPEN, { inline: true });
  } catch (e) {
    if (!(e instanceof StartupError)) throw e;
    io.err(e.message);
    return FAILED;
  }
  try {
    return await work(services.identity, config);
  } catch (e) {
    // refusals carry words for a person; anything else is a bug and keeps its stack
    if (!(e instanceof HttpError)) throw e;
    io.err(e.message);
    return FAILED;
  } finally {
    await services.close();
  }
}

function usage(io: Output, lines: string[]): number {
  for (const line of lines) io.err(line);
  return USAGE;
}

/** An argument the command line could not use, with the reason in a sentence. */
class BadArgument extends Error {}

/** `value` as `schema` reads it; a BadArgument naming `what` otherwise. */
function argument<S extends z.ZodType>(
  schema: S,
  what: string,
  value: string | undefined,
): z.output<S> {
  const parsed = schema.safeParse(value);
  if (!parsed.success)
    // the same words as the API's: "must be one of: admin, member"
    throw new BadArgument(
      `The ${what} ${fieldIssues(parsed.error)[0]?.message ?? 'is not valid'}.`,
    );
  return parsed.data;
}

const USER_USAGE = [
  'Usage:',
  '  countersign user list',
  '  countersign user create <email> <name> [--admin]',
  '  countersign user reset-password <email>',
  '  countersign user sign-out <email>',
  '  countersign user set-role <email> <admin|member>',
];

const plural = (n: number, one: string): string => `${n} ${one}${n === 1 ? '' : 's'}`;

/** "Ended 1 session and 2 API tokens of ada@example.com." */
function ended(email: string, access: { sessions: number; tokens: number }): string {
  return `Ended ${plural(access.sessions, 'session')} and ${plural(access.tokens, 'API token')} of ${email}.`;
}

function findAccount(identity: IdentityCore, email: string): { id: string; email: string } {
  const account = identity.db.users.byEmail(email);
  if (!account?.email)
    throw new HttpError('not_found', `There is no account with the address ${email}.`);
  return { id: account.id, email: account.email };
}

/** `user …`: accounts, for the operator. */
export async function userCommand(argv: string[], io: Output = terminal): Promise<number> {
  try {
    return await runUser(argv, io);
  } catch (e) {
    if (!(e instanceof BadArgument)) throw e;
    return usage(io, [e.message]);
  }
}

async function runUser(argv: string[], io: Output): Promise<number> {
  const [action, ...rest] = argv;
  let parsed;
  try {
    parsed = parseArgs({
      args: rest,
      options: { admin: { type: 'boolean', default: false } },
      allowPositionals: true,
    });
  } catch (e) {
    return usage(io, [(e as Error).message, ...USER_USAGE]);
  }
  const args = parsed.positionals;
  switch (action) {
    case 'list': {
      if (args.length) return usage(io, USER_USAGE);
      return withIdentity(io, ({ db }) => {
        const people = db.users.all().map((user) => db.users.account(user.id));
        for (const account of people) {
          if (!account) continue;
          const password =
            db.users.passwordHash(account.id) === null ? 'no password' : 'password set';
          io.out(
            [account.id, account.email ?? '-', account.role, password, account.name].join('\t'),
          );
        }
        return OK;
      });
    }
    case 'create': {
      if (args.length !== 2) return usage(io, USER_USAGE);
      const email = argument(Email, 'address', args[0]);
      const name = argument(PersonName, 'name', args[1]);
      return withIdentity(io, async (identity, config) => {
        const role = parsed.values.admin ? 'admin' : 'member';
        const { link } = await createUser(
          identity,
          COMMAND_LINE,
          { name, email, role },
          appOrigin(config),
        );
        io.out(
          `Created ${role} ${email}. Send them this link to choose a password (it works once, for 24 hours):`,
        );
        io.out(link);
        return OK;
      });
    }
    case 'reset-password': {
      if (args.length !== 1) return usage(io, USER_USAGE);
      const email = argument(Email, 'address', args[0]);
      return withIdentity(io, (identity, config) => {
        const account = findAccount(identity, email);
        // whoever knows the old password, or holds a token made with it, is out now, not when
        // the link is used
        const reset = resetPasswordLink(identity, COMMAND_LINE, account.id, appOrigin(config));
        io.out(
          `${ended(account.email, reset.ended)} A link for them to choose a new password (it works once, for 24 hours):`,
        );
        io.out(reset.link);
        return OK;
      });
    }
    case 'sign-out': {
      if (args.length !== 1) return usage(io, USER_USAGE);
      const email = argument(Email, 'address', args[0]);
      return withIdentity(io, (identity) => {
        const account = findAccount(identity, email);
        io.out(ended(account.email, endUserAccess(identity, COMMAND_LINE, account.id)));
        return OK;
      });
    }
    case 'set-role': {
      if (args.length !== 2) return usage(io, USER_USAGE);
      const email = argument(Email, 'address', args[0]);
      const role = argument(InstanceRole, 'role', args[1]);
      return withIdentity(io, (identity) => {
        const account = findAccount(identity, email);
        setUserRole(identity, COMMAND_LINE, account.id, role);
        io.out(`${account.email} is now ${role === 'admin' ? 'an administrator' : 'a member'}.`);
        return OK;
      });
    }
    default:
      return usage(io, USER_USAGE);
  }
}

const CANNOT_UPGRADE = 'The database cannot be brought up to date:';

/** `migrate`: apply the migrations the database has not had, and say which. */
export async function migrateCommand(argv: string[], io: Output = terminal): Promise<number> {
  if (argv.length) return usage(io, ['Usage: countersign migrate']);
  let config: Config;
  try {
    config = settingsOrFail();
  } catch (e) {
    if (!(e instanceof StartupError)) throw e;
    io.err(e.message);
    return FAILED;
  }
  let applied: number[] = [];
  try {
    dataFolderOrFail(config, CANNOT_UPGRADE);
    try {
      Db.open(config.databaseFile, (versions) => (applied = versions)).close();
    } catch (e) {
      throw databaseProblem(e, config, CANNOT_UPGRADE);
    }
  } catch (e) {
    if (!(e instanceof StartupError)) throw e;
    io.err(e.message);
    return FAILED;
  }
  io.out(
    applied.length
      ? `Applied migration${applied.length === 1 ? '' : 's'} ${applied.join(', ')}. The database is up to date.`
      : 'The database is already up to date.',
  );
  return OK;
}

/** `countersign backup <folder>`: while the server runs, or not. */
export async function backupCommand(argv: string[], io: Output = terminal): Promise<number> {
  if (argv.length !== 1) return usage(io, ['Usage: countersign backup <new folder>']);
  return withConfig(io, (config) => {
    const made = backup(config, path.resolve(argv[0]));
    io.out(
      `Backed up the database (schema ${made.schemaVersion}) and ${made.files} stored file${made.files === 1 ? '' : 's'} (${megabytes(made.bytes)}) to ${path.resolve(argv[0])}. Keep it as safe as the data folder: it holds the instance's keys.`,
    );
    return OK;
  });
}

/** `countersign restore <folder>`: into an empty data folder, with the server stopped. */
export async function restoreCommand(argv: string[], io: Output = terminal): Promise<number> {
  if (argv.length !== 1) return usage(io, ['Usage: countersign restore <backup folder>']);
  return withConfig(io, (config) => {
    const done = restore(config, path.resolve(argv[0]));
    io.out(
      `Restored the backup of ${done.manifest.createdAt} into ${config.dataDir}: the database and ${done.manifest.files} stored file${done.manifest.files === 1 ? '' : 's'}, each checked.${done.migrated.length ? ` Applied migrations ${done.migrated.join(', ')}.` : ''}`,
    );
    return OK;
  });
}

function megabytes(bytes: number): string {
  return `${(bytes / 1_048_576).toFixed(1)} MB`;
}

/** Run `work` with the settings, turning a bad setting or a refused backup into one line. */
function withConfig(io: Output, work: (config: Config) => number): number {
  try {
    return work(settingsOrFail());
  } catch (e) {
    if (!(e instanceof StartupError) && !(e instanceof BackupError)) throw e;
    io.err(e.message);
    return FAILED;
  }
}

export const serverCommands: Record<ServerCommandName, Command> = {
  serve: {
    summary: SERVER_COMMAND_SUMMARIES.serve,
    run: async (argv) => {
      if (argv.length)
        return usage(terminal, [
          'Usage: countersign serve (settings come from COUNTERSIGN_* variables)',
        ]);
      try {
        return await serve();
      } catch (e) {
        if (!(e instanceof StartupError)) throw e;
        terminal.err(e.message);
        return FAILED;
      }
    },
  },
  migrate: {
    summary: SERVER_COMMAND_SUMMARIES.migrate,
    run: (argv) => migrateCommand(argv),
  },
  user: {
    summary: SERVER_COMMAND_SUMMARIES.user,
    run: (argv) => userCommand(argv),
  },
  backup: {
    summary: SERVER_COMMAND_SUMMARIES.backup,
    run: (argv) => backupCommand(argv),
  },
  restore: {
    summary: SERVER_COMMAND_SUMMARIES.restore,
    run: (argv) => restoreCommand(argv),
  },
};
