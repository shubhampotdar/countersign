/**
 * Settings, read once at startup from environment variables named
 * COUNTERSIGN_*. Each is checked against the schema below; a bad value stops
 * the server with a message naming the variable (never repeating its value,
 * which may be a secret). Every setting is documented in
 * docs/configuration.md and .env.example, and a test keeps the three in step.
 */
import { isIP } from 'node:net';
import os from 'node:os';
import path from 'node:path';
import { z } from 'zod';
// the limits are data only: importing them loads nothing of the engine's readers
import { DEFAULT_LIMITS, type LimitCode, type Limits } from '../engine/common/limits';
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

/** Listen addresses only this machine can reach. */
const LOOPBACK = new Set(['localhost', '127.0.0.1', '::1', '[::1]']);
export function isLoopback(host: string): boolean {
  return LOOPBACK.has(host.toLowerCase());
}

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

/** Where email is sent from: an SMTP server, with its user name and password if it needs them. */
const SmtpUrl = z
  .url({
    protocol: /^smtps?$/,
    error: 'must be an SMTP address such as smtps://user:password@mail.example.com:465',
  })
  .refine(
    (url) => !URL.canParse(url) || (!new URL(url).search && new URL(url).pathname.length <= 1),
    'must be the server alone, with no path or query',
  );

const EmailFrom = z
  .string()
  .trim()
  .max(254)
  .regex(
    /^(?:[^<>\r\n]{1,100} <[^\s<>@]+@[^\s<>@]+>|[^\s<>@]+@[^\s<>@]+)$/,
    'must be an email address, or a name and an address such as Countersign <countersign@example.com>',
  );

/**
 * The heap each engine worker may use (D12): every engine operation on a file
 * the default limits accept stays within 1.5 GB at this cap, and uncapped V8
 * lets garbage pile up past it (benchmarks/engine/RESULTS.md).
 */
export const WORKER_HEAP_MB = 1280;
/**
 * Memory one worker may take in all: its heap, plus the files' bytes held
 * outside it. Every engine operation stays within it at the heap above
 * (benchmarks/engine/RESULTS.md), so workers are counted by it.
 */
export const WORKER_MEMORY_MB = 1536;

/** `cellsInRange` -> `CELLS_IN_RANGE`. */
function screamingSnake(name: string): string {
  return name.replace(/[A-Z]/g, (letter) => `_${letter}`).toUpperCase();
}

/**
 * One setting per engine limit (D14), named from the engine's `Limits` type so
 * a limit the engine adds is a setting at once: `cells` is
 * COUNTERSIGN_LIMIT_CELLS. Limits counted in bytes are set in megabytes,
 * `partBytes` as COUNTERSIGN_LIMIT_PART_MB.
 */
const LIMIT_SETTINGS = (Object.keys(DEFAULT_LIMITS) as LimitCode[]).map((code) => {
  const inBytes = code.endsWith('Bytes');
  const stem = screamingSnake(inBytes ? code.slice(0, -'Bytes'.length) : code);
  const unit = inBytes ? MEGABYTE : 1;
  return {
    code,
    unit,
    name: `COUNTERSIGN_LIMIT_${stem}${inBytes ? '_MB' : ''}`,
    fallback: Math.max(1, Math.round(DEFAULT_LIMITS[code] / unit)),
  };
});

/** The variable that sets each engine limit, for the documentation and the tests. */
export const LIMIT_SETTING_NAMES: Readonly<Record<LimitCode, string>> = Object.fromEntries(
  LIMIT_SETTINGS.map(({ code, name }) => [code, name]),
) as Record<LimitCode, string>;

const limitSchemas = Object.fromEntries(
  LIMIT_SETTINGS.map(({ name, fallback }) => [name, WholeNumber(1, 999_999_999).default(fallback)]),
);

/** Every setting, by its variable name. Defaults are what an unset variable means. */
const Settings = z.object({
  ...limitSchemas,
  COUNTERSIGN_WORKER_MEMORY_MB: WholeNumber(256, 1_048_576).optional(),
  COUNTERSIGN_TASK_SECONDS: WholeNumber(5, 3600).default(120),
  COUNTERSIGN_TASK_QUEUE: WholeNumber(1, 10_000).default(64),
  COUNTERSIGN_TASKS_PER_PERSON: WholeNumber(1, 1000).default(4),
  COUNTERSIGN_WORKSPACES_PER_PERSON: WholeNumber(1, 100_000).default(20),
  COUNTERSIGN_CACHE_MB: WholeNumber(0, 65_536).default(256),
  COUNTERSIGN_MODEL_CACHE_MB: WholeNumber(0, 1024).default(256),
  COUNTERSIGN_SHUTDOWN_SECONDS: WholeNumber(1, 600).default(30),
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
  COUNTERSIGN_SMTP_URL: SmtpUrl.optional(),
  COUNTERSIGN_EMAIL_FROM: EmailFrom.optional(),
  COUNTERSIGN_WEBHOOKS_ALLOW_PRIVATE: Flag.default(false),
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
  /** what a file may contain (D14) */
  limits: Limits;
  /** engine workers, each taking up to WORKER_MEMORY_MB */
  workers: number;
  /** an engine task running longer is stopped */
  taskTimeoutMs: number;
  /** engine tasks waiting for a worker; past this the server answers 503 */
  taskQueue: number;
  /** engine tasks one person may have running or waiting at once */
  tasksPerPerson: number;
  /** workspaces one account that is not an administrator may create, in all */
  workspacesPerPerson: number;
  /** results of engine work kept by the request thread */
  cacheBytes: number;
  /** parsed files kept by each worker */
  modelCacheBytes: number;
  /** each worker's heap: what the engine needs, and its cache of parsed files on top */
  workerHeapMb: number;
  /** how long a stopping server waits for requests in flight */
  shutdownMs: number;
  /** where email goes out (D18); null: no email, and links are shown to whoever made them */
  email: { smtpUrl: string; from: string } | null;
  /** let webhooks reach private, loopback and link-local addresses (D19) */
  webhooksAllowPrivate: boolean;
}

/** A setting has a bad value; the message names each one and what it must be. */
export class ConfigError extends Error {
  override name = 'ConfigError';
}

/**
 * Read the settings from `env`. Relative paths are taken from `cwd`. `PORT`
 * is read when COUNTERSIGN_PORT is not set, since hosting platforms set it.
 */
export function loadConfig(
  env: NodeJS.ProcessEnv = process.env,
  cwd = process.cwd(),
  memory = machineMemory(),
): Config {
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
  if (Boolean(s.COUNTERSIGN_SMTP_URL) !== Boolean(s.COUNTERSIGN_EMAIL_FROM))
    throw new ConfigError(
      'The server cannot start: COUNTERSIGN_SMTP_URL and COUNTERSIGN_EMAIL_FROM go together; set both to send email, or neither. See docs/configuration.md.',
    );
  // other machines can reach it: the Host check needs the one address people use (D15)
  if (s.COUNTERSIGN_HOST && !isLoopback(s.COUNTERSIGN_HOST) && !s.COUNTERSIGN_BASE_URL)
    throw new ConfigError(
      `The server cannot start: COUNTERSIGN_HOST is ${s.COUNTERSIGN_HOST}, which other machines can reach, so set COUNTERSIGN_BASE_URL to the address people use to open it (https://countersign.example.com). See docs/configuration.md.`,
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
    limits: limitsFrom(s),
    workers: workersFor(
      s.COUNTERSIGN_WORKER_MEMORY_MB ?? Math.floor(memory / MEGABYTE / 2),
      s.COUNTERSIGN_MODEL_CACHE_MB,
    ),
    workerHeapMb: WORKER_HEAP_MB + s.COUNTERSIGN_MODEL_CACHE_MB,
    taskTimeoutMs: s.COUNTERSIGN_TASK_SECONDS * 1000,
    taskQueue: s.COUNTERSIGN_TASK_QUEUE,
    tasksPerPerson: s.COUNTERSIGN_TASKS_PER_PERSON,
    workspacesPerPerson: s.COUNTERSIGN_WORKSPACES_PER_PERSON,
    cacheBytes: s.COUNTERSIGN_CACHE_MB * MEGABYTE,
    modelCacheBytes: s.COUNTERSIGN_MODEL_CACHE_MB * MEGABYTE,
    shutdownMs: s.COUNTERSIGN_SHUTDOWN_SECONDS * 1000,
    email:
      s.COUNTERSIGN_SMTP_URL && s.COUNTERSIGN_EMAIL_FROM
        ? { smtpUrl: s.COUNTERSIGN_SMTP_URL, from: s.COUNTERSIGN_EMAIL_FROM }
        : null,
    webhooksAllowPrivate: s.COUNTERSIGN_WEBHOOKS_ALLOW_PRIVATE,
  };
}

/** The engine limits the settings ask for. */
function limitsFrom(settings: Record<string, unknown>): Limits {
  const limits = { ...DEFAULT_LIMITS };
  for (const { code, name, unit } of LIMIT_SETTINGS) limits[code] = Number(settings[name]) * unit;
  return limits;
}

/**
 * As many workers as fit in `memoryMb`, and at least one. Each takes
 * WORKER_MEMORY_MB, and its cache of parsed files on top: the engine's
 * measurements assume a heap with nothing else in it.
 */
export function workersFor(memoryMb: number, modelCacheMb = 0): number {
  return Math.max(1, Math.floor(memoryMb / (WORKER_MEMORY_MB + modelCacheMb)));
}

/** The memory this process may use: a container's limit when it has one, else the machine's. */
export function machineMemory(): number {
  const total = os.totalmem();
  const constrained = process.constrainedMemory();
  return constrained > 0 && constrained < total ? constrained : total;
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
