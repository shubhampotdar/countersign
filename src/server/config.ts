/**
 * Settings, read once at startup from environment variables named
 * COUNTERSIGN_*. Each is checked against the schema below; a bad value stops
 * the server with a message naming the variable (never repeating its value,
 * which may be a secret). Every setting is documented in
 * docs/configuration.md and .env.example, and a test keeps the three in step.
 */
import path from 'node:path';
import { z } from 'zod';
import { DATABASE_FILE } from './db';

const LOG_LEVELS = ['debug', 'info', 'warn', 'error'] as const;
export type LogLevel = (typeof LOG_LEVELS)[number];

const MEGABYTE = 1024 * 1024;

const Port = z
  .string()
  .regex(/^\d{1,5}$/, 'must be a port number from 1 to 65535')
  .transform(Number)
  .pipe(
    z
      .number()
      .int()
      .min(1, 'must be a port number from 1 to 65535')
      .max(65535, 'must be a port number from 1 to 65535'),
  );

const WholeNumber = (min: number, max: number) =>
  z
    .string()
    .regex(/^\d+$/, `must be a whole number from ${min} to ${max}`)
    .transform(Number)
    .pipe(z.number().int().min(min, `must be at least ${min}`).max(max, `must be at most ${max}`));

/** Every setting, by its variable name. Defaults are what an unset variable means. */
const Settings = z.object({
  COUNTERSIGN_DATA: z.string().min(1, 'must not be empty').default('data'),
  COUNTERSIGN_PORT: Port.default(4300),
  COUNTERSIGN_HOST: z.string().min(1, 'must not be empty').optional(),
  COUNTERSIGN_LOG_LEVEL: z
    .enum(LOG_LEVELS, `must be one of ${LOG_LEVELS.join(', ')}`)
    .default('info'),
  COUNTERSIGN_DIST: z.string().min(1, 'must not be empty').default('dist/web'),
  COUNTERSIGN_MAX_UPLOAD_MB: WholeNumber(1, 2048).default(100),
});

/** The names of every setting, for the documentation test. */
export const SETTING_NAMES: readonly string[] = Object.keys(Settings.shape);

export interface Config {
  /** the data folder: the database and the stored files */
  dataDir: string;
  databaseFile: string;
  blobDir: string;
  port: number;
  /** the address to listen on; undefined listens on every interface */
  host: string | undefined;
  logLevel: LogLevel;
  /** the built web app */
  webDir: string;
  maxUploadBytes: number;
}

/** A setting has a bad value; the message names each one and what it must be. */
export class ConfigError extends Error {
  override name = 'ConfigError';
}

/**
 * Read the settings from `env`. Relative paths are taken from `cwd`. `PORT`
 * is read when COUNTERSIGN_PORT is not set, since hosting platforms set it.
 */
export function loadConfig(env: NodeJS.ProcessEnv = process.env, cwd = process.cwd()): Config {
  const given: Record<string, string> = {};
  for (const name of SETTING_NAMES) {
    const value = env[name];
    // an empty variable is how a compose file or .env leaves a setting unset
    if (value !== undefined && value !== '') given[name] = value;
  }
  if (given.COUNTERSIGN_PORT === undefined && env.PORT) given.COUNTERSIGN_PORT = env.PORT;
  const parsed = Settings.safeParse(given);
  if (!parsed.success) {
    const problems = parsed.error.issues.map(
      (issue) => `${String(issue.path[0])} ${issue.message}.`,
    );
    throw new ConfigError(
      `The server cannot start: ${problems.join(' ')} See docs/configuration.md.`,
    );
  }
  const s = parsed.data;
  const dataDir = path.resolve(cwd, s.COUNTERSIGN_DATA);
  return {
    dataDir,
    databaseFile: path.join(dataDir, DATABASE_FILE),
    blobDir: path.join(dataDir, 'blobs'),
    port: s.COUNTERSIGN_PORT,
    host: s.COUNTERSIGN_HOST,
    logLevel: s.COUNTERSIGN_LOG_LEVEL,
    webDir: path.resolve(cwd, s.COUNTERSIGN_DIST),
    maxUploadBytes: s.COUNTERSIGN_MAX_UPLOAD_MB * MEGABYTE,
  };
}

/** COUNTERSIGN_* variables that are not settings: most likely a typo, worth a warning. */
export function unknownSettings(env: NodeJS.ProcessEnv = process.env): string[] {
  return Object.keys(env).filter(
    (name) => name.startsWith('COUNTERSIGN_') && !SETTING_NAMES.includes(name),
  );
}
