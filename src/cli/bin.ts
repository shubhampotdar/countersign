/**
 * `countersign`, the command line (D26): `npm run countersign -- <command>`
 * from a checkout, `node dist/server/countersign.js <command>` once built.
 * The file commands (diff, merge, stamp, verify-evidence) need no server; the
 * operator commands (serve, migrate, user, backup, restore) load it, from
 * src/server/cli.ts, only when one is run, so a Git driver calling `diff`
 * never opens a database.
 */
import { SERVER_COMMAND_SUMMARIES, type ServerCommandName } from '../server/cli-summaries';
import { type Command, fileCommands, runCli } from './main';

const serverCommands = Object.fromEntries(
  Object.entries(SERVER_COMMAND_SUMMARIES).map(([name, summary]): [string, Command] => [
    name,
    {
      summary,
      run: async (argv) =>
        (await import('../server/cli')).serverCommands[name as ServerCommandName].run(argv),
    },
  ]),
);

void runCli(process.argv.slice(2), { ...fileCommands, ...serverCommands }).then((code) => {
  process.exitCode = code;
});
