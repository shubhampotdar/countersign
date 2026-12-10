/**
 * The operator commands' one-line summaries, apart from the commands
 * (cli.ts) so the program (src/cli/bin.ts) can list them without loading the
 * server.
 */
export const SERVER_COMMAND_SUMMARIES = {
  serve: 'Run the server, with the settings in COUNTERSIGN_* variables',
  migrate: 'Bring the database up to date (the server also does this when it starts)',
  user: 'List accounts, create one, make a password-reset link, or change a role',
  backup: 'Copy the database and stored files into a new folder (the server may be running)',
  restore: 'Put a backup into an empty data folder, checking every file (stop the server first)',
} as const;

export type ServerCommandName = keyof typeof SERVER_COMMAND_SUMMARIES;
