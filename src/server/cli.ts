/**
 * The operator commands of `countersign` (D26), for whoever runs the server:
 *
 *   countersign serve                          run the server
 *   countersign migrate                        bring the database up to date, and say so
 *   countersign user list                      everyone, with their address and role
 *   countersign user create <email> <name> [--admin]
 *                                              an account, and a link to set its password
 *   countersign user reset-password <email>    a link to set a new password
 *   countersign user set-role <email> <admin|member>
 *
 * They read the same settings as the server (COUNTERSIGN_DATA above all). A
 * link is printed for the operator to pass on, since the server sends no
 * email yet; it works once, for 24 hours, and goes to COUNTERSIGN_BASE_URL.
 * The file commands (diff, merge, stamp, verify-evidence) are the command
 * line's own (src/cli); src/cli/bin.ts puts both sets together.
 */
import { parseArgs } from 'node:util';
import type { z } from 'zod';
import { Email, PersonName } from '../shared/api/common';
import { InstanceRole } from '../shared/api/identity';
import { createAccount, createPasswordReset } from './auth/accounts';
import type { IdentityCore } from './auth/core';
import type { Config } from './config';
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

/** Where links point: COUNTERSIGN_BASE_URL, or this machine on the configured port. */
function origin(config: Config): string {
  return config.baseUrl ?? `http://localhost:${config.port}`;
}

/** Open the database and the identity core with the server's settings, run `work`, close. */
async function withIdentity(
  io: Output,
  work: (identity: IdentityCore, config: Config) => Promise<number> | number,
): Promise<number> {
  let config: Config;
  let services;
  try {
    config = settingsOrFail();
    services = servicesOrFail(config, createLogger('warn'));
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
    services.db.close();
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
    throw new BadArgument(`The ${what} ${parsed.error.issues[0]?.message ?? 'is not valid'}.`);
  return parsed.data;
}

const USER_USAGE = [
  'Usage:',
  '  countersign user list',
  '  countersign user create <email> <name> [--admin]',
  '  countersign user reset-password <email>',
  '  countersign user set-role <email> <admin|member>',
];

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
        if (config.demo) {
          io.err('The demo has no accounts: unset COUNTERSIGN_DEMO to manage them.');
          return FAILED;
        }
        const role = parsed.values.admin ? 'admin' : 'member';
        const id = await createAccount(identity, { name, email, role, password: null });
        io.out(
          `Created ${role} ${email}. Send them this link to choose a password (it works once, for 24 hours):`,
        );
        io.out(createPasswordReset(identity, id, origin(config)));
        return OK;
      });
    }
    case 'reset-password': {
      if (args.length !== 1) return usage(io, USER_USAGE);
      const email = argument(Email, 'address', args[0]);
      return withIdentity(io, (identity, config) => {
        const account = findAccount(identity, email);
        io.out(
          `A link for ${account.email} to choose a new password (it works once, for 24 hours):`,
        );
        io.out(createPasswordReset(identity, account.id, origin(config)));
        return OK;
      });
    }
    case 'set-role': {
      if (args.length !== 2) return usage(io, USER_USAGE);
      const email = argument(Email, 'address', args[0]);
      const role = argument(InstanceRole, 'role', args[1]);
      return withIdentity(io, (identity) => {
        const account = findAccount(identity, email);
        identity.db.users.setRole(account.id, role);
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

export const serverCommands: Record<string, Command> = {
  serve: {
    summary: 'Run the server, with the settings in COUNTERSIGN_* variables',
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
    summary: 'Bring the database up to date (the server also does this when it starts)',
    run: (argv) => migrateCommand(argv),
  },
  user: {
    summary: 'List accounts, create one, make a password-reset link, or change a role',
    run: (argv) => userCommand(argv),
  },
};
