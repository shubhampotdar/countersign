/**
 * `countersign`, the command line (D26): `npm run countersign -- <command>`.
 * The operator commands (serve, migrate, user) come from src/server/cli.ts and
 * are loaded only when one is asked for. The file commands (diff, merge,
 * stamp, verify-evidence) join them through `runCli` once src/cli/main.ts
 * exists (seam 5); until then this entry point knows the operator commands
 * only.
 */

async function main(argv: string[]): Promise<number> {
  const { serverCommands } = await import('../server/cli');
  const [name, ...rest] = argv;
  const command = name === undefined ? undefined : serverCommands[name];
  if (!command) {
    const width = Math.max(...Object.keys(serverCommands).map((key) => key.length));
    const lines = Object.entries(serverCommands).map(
      ([key, c]) => `  countersign ${key.padEnd(width)}  ${c.summary}`,
    );
    const help = name === undefined || name === '--help' || name === 'help';
    process[help ? 'stdout' : 'stderr'].write(
      [...(help ? [] : [`Unknown command “${name}”.`]), 'Commands:', ...lines, ''].join('\n'),
    );
    return help ? 0 : 2;
  }
  return command.run(rest);
}

void main(process.argv.slice(2)).then((code) => {
  process.exitCode = code;
});
