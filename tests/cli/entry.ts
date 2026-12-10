/**
 * The file commands as a program, for tests that run them as a shell (or Git)
 * would: `tsx tests/cli/entry.ts <command> ...`. src/cli/bin.ts is the real
 * entry point and adds the operator commands; this one needs no server.
 */
import { fileCommands, runCli } from '../../src/cli/main';

void runCli(process.argv.slice(2), fileCommands).then((code) => {
  process.exitCode = code;
});
