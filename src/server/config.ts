/**
 * Settings, read once at startup from environment variables named
 * COUNTERSIGN_*. Each is checked against the schema below; a bad value stops
 * the server with a message naming the variable (never repeating its value,
 * which may be a secret). Every setting is documented in
 * docs/configuration.md and .env.example, and a test keeps the three in step.
 */
import { isIP } from 'node:net';
import path from 'node:path';
import { z } from 'zod';
import { DATABASE_FILE } from './db';

const LOG_LEVELS = ['debug', 'info', 'warn', 'error'] as const;
export type LogLevel = (typeof LOG_LEVELS)[number];

const MEGABYTE = 1024 * 1024;
const DAY_MS = 24 * 60 * 60 * 1000;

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

// nine digits at most, so the number is exact before its range is checked
const WholeNumber = (min: number, max: number) =>
  z
    .string()
    .regex(/^\d{1,9}$/, `must be a whole number from ${min} to ${max}`)
    .transform(Number)
    .pipe(z.number().int().min(min, `must be at least ${min}`).max(max, `must be at most ${max}`));

const Flag = z
  .enum(['true', 'false'], 'must be true or false')
  .transform((value) => value === 'true');

/** Nothing after the host and port but a lone `/`, and no user name or password. */
function isOriginOnly(url: URL): boolean {
  return url.pathname === '/' && !url.search && !url.hash && !url.username && !url.password;
}

/** A folder or file path: not empty, and not only spaces (a quoting slip in a compose file). */
const PathSetting = (fallback: string) =>
  z
    .string()
    .refine((value) => value.trim() !== '', 'must not be blank')
    .default(fallback);

/** A label of a host name: letters, digits and hyphens, not starting or ending with a hyphen. */
const LABEL = /^[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?$/;

/** Where the server listens unless COUNTERSIGN_HOST says otherwise: this machine only. */
export const DEFAULT_HOST = '127.0.0.1';

/** The address to listen on: an IP address, or a host name such as localhost. */
const Host = z
  .string()
  .refine(
    (host) =>
      isIP(host) !== 0 ||
      (host.length <= 253 && host.split('.').every((label) => LABEL.test(label))),
    'must be a host name or an IP address, such as 127.0.0.1 or 0.0.0.0',
  );

/**
 * The address people open the app at: http(s)://host[:port] and nothing more.
 * Parsed once here and kept as its origin, written as a browser writes the
 * Origin header (scheme and host in lower case, no default port): the
 * cross-site check compares with it, links start with it, and its scheme
 * decides whether the cookie is Secure.
 */
const BaseUrl = z
  .url({ protocol: /^https?$/, error: 'must be a web address starting with http:// or https://' })
  // zod checks this even when the value is not a URL, which the check before has said already
  .refine(
    (url) => !URL.canParse(url) || isOriginOnly(new URL(url)),
    'must be the address alone, such as https://countersign.example.com, with no path, query, # or password; serving Countersign under a path is not supported',
  )
  .transform((url) => new URL(url).origin);

/** Every setting, by its variable name. Defaults are what an unset variable means. */
const Settings = z.object({
  COUNTERSIGN_DATA: PathSetting('data'),
  COUNTERSIGN_PORT: Port.default(4300),
  COUNTERSIGN_HOST: Host.optional(),
  COUNTERSIGN_LOG_LEVEL: z
    .enum(LOG_LEVELS, `must be one of ${LOG_LEVELS.join(', ')}`)
    .default('info'),
  COUNTERSIGN_DIST: PathSetting('dist/web'),
  COUNTERSIGN_MAX_UPLOAD_MB: WholeNumber(1, 2048).default(100),
  COUNTERSIGN_BASE_URL: BaseUrl.optional(),
  COUNTERSIGN_TRUST_PROXY: WholeNumber(0, 10).default(0),
  COUNTERSIGN_SESSION_IDLE_DAYS: WholeNumber(1, 365).default(14),
  COUNTERSIGN_SESSION_MAX_DAYS: WholeNumber(1, 365).default(30),
  COUNTERSIGN_DEMO: Flag.default(false),
});

/** The names of every setting, for the documentation test. */
export const SETTING_NAMES: readonly string[] = Object.keys(Settings.shape);

export interface Config {
  /** the data folder: the database and the stored files */
  dataDir: string;
  databaseFile: string;
  blobDir: string;
  port: number;
  /** the address to listen on: this machine only unless set; 0.0.0.0 is every interface */
  host: string;
  logLevel: LogLevel;
  /** the built web app */
  webDir: string;
  maxUploadBytes: number;
  /**
   * where people open the app, as its origin (https://host[:port]), for links, the cross-site
   * check and secure cookies; undefined: taken from each request
   */
  baseUrl: string | undefined;
  /** how many reverse proxies in front of the server to believe about the client's address */
  trustProxy: number;
  /** a session ends after this long unused... */
  sessionIdleMs: number;
  /** ...or this long after sign-in, whichever comes first */
  sessionMaxMs: number;
  /** the sample data, signed in as a sample person without a password (D9) */
  demo: boolean;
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
  // a problem with the port names the variable it came from
  const portVariable =
    given.COUNTERSIGN_PORT === undefined && env.PORT ? 'PORT' : 'COUNTERSIGN_PORT';
  if (portVariable === 'PORT') given.COUNTERSIGN_PORT = String(env.PORT);
  const parsed = Settings.safeParse(given);
  if (!parsed.success) {
    const problems = parsed.error.issues.map((issue) => {
      const name = String(issue.path[0]);
      return `${name === 'COUNTERSIGN_PORT' ? portVariable : name} ${issue.message}.`;
    });
    throw new ConfigError(
      `The server cannot start: ${problems.join(' ')} See docs/configuration.md.`,
    );
  }
  const s = parsed.data;
  if (s.COUNTERSIGN_SESSION_IDLE_DAYS > s.COUNTERSIGN_SESSION_MAX_DAYS)
    throw new ConfigError(
      'The server cannot start: COUNTERSIGN_SESSION_IDLE_DAYS must not be more than COUNTERSIGN_SESSION_MAX_DAYS. See docs/configuration.md.',
    );
  const dataDir = path.resolve(cwd, s.COUNTERSIGN_DATA);
  return {
    dataDir,
    databaseFile: path.join(dataDir, DATABASE_FILE),
    blobDir: path.join(dataDir, 'blobs'),
    port: s.COUNTERSIGN_PORT,
    // nothing is reachable from the network until the operator says so; the container image
    // sets 0.0.0.0, since its network is its own
    host: s.COUNTERSIGN_HOST ?? DEFAULT_HOST,
    logLevel: s.COUNTERSIGN_LOG_LEVEL,
    webDir: path.resolve(cwd, s.COUNTERSIGN_DIST),
    maxUploadBytes: s.COUNTERSIGN_MAX_UPLOAD_MB * MEGABYTE,
    baseUrl: s.COUNTERSIGN_BASE_URL,
    trustProxy: s.COUNTERSIGN_TRUST_PROXY,
    sessionIdleMs: s.COUNTERSIGN_SESSION_IDLE_DAYS * DAY_MS,
    sessionMaxMs: s.COUNTERSIGN_SESSION_MAX_DAYS * DAY_MS,
    demo: s.COUNTERSIGN_DEMO,
  };
}

/**
 * Where links point: COUNTERSIGN_BASE_URL, or else the address the server listens on, so a link
 * printed on the server opens the server that is running (and its cookie's host). An address that
 * means every interface becomes this machine's loopback.
 */
export function appOrigin(config: Pick<Config, 'baseUrl' | 'host' | 'port'>): string {
  if (config.baseUrl) return config.baseUrl;
  const host = { '0.0.0.0': '127.0.0.1', '::': '::1' }[config.host] ?? config.host;
  return `http://${isIP(host) === 6 ? `[${host}]` : host}:${config.port}`;
}

/** COUNTERSIGN_* variables that are not settings: most likely a typo, worth a warning. */
export function unknownSettings(env: NodeJS.ProcessEnv = process.env): string[] {
  return Object.keys(env).filter(
    (name) => name.startsWith('COUNTERSIGN_') && !SETTING_NAMES.includes(name),
  );
}
