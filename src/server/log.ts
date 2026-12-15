/**
 * The server's log: one JSON object per line on standard output, for any log
 * collector to read. Each line has `time`, `level` and `message`, and for a
 * request its `requestId`, `userId`, `route`, `status` and `durationMs`.
 *
 * Never log a password, a token, a cookie, file contents or formula text.
 * Errors from outside the server's own code (the engine, libraries) can quote
 * a file, so `errorFields` keeps only their type and stack frames.
 */
import type { LogLevel } from './config';

const RANK: Record<LogLevel, number> = { debug: 10, info: 20, warn: 30, error: 40 };

export type LogValue = string | number | boolean | null | undefined;
export type LogFields = Record<string, LogValue>;

export interface Logger {
  debug(message: string, fields?: LogFields): void;
  info(message: string, fields?: LogFields): void;
  warn(message: string, fields?: LogFields): void;
  error(message: string, fields?: LogFields): void;
  /** A logger that adds `fields` to every line. */
  child(fields: LogFields): Logger;
}

/** Where lines go: standard output unless a test collects them. */
export type LineWriter = (line: string) => void;

const toStdout: LineWriter = (line) => {
  process.stdout.write(`${line}\n`);
};

/** The fields every line has, which no other field may replace. */
const RESERVED = new Set(['time', 'level', 'message']);

function own(fields: LogFields): LogFields {
  const kept: LogFields = {};
  for (const [name, value] of Object.entries(fields)) if (!RESERVED.has(name)) kept[name] = value;
  return kept;
}

export function createLogger(
  level: LogLevel,
  write: LineWriter = toStdout,
  base: LogFields = {},
): Logger {
  const at =
    (lineLevel: LogLevel) =>
    (message: string, fields: LogFields = {}) => {
      if (RANK[lineLevel] < RANK[level]) return;
      write(
        JSON.stringify({
          time: new Date().toISOString(),
          level: lineLevel,
          message,
          ...own(base),
          ...own(fields),
        }),
      );
    };
  return {
    debug: at('debug'),
    info: at('info'),
    warn: at('warn'),
    error: at('error'),
    child: (fields) => createLogger(level, write, { ...base, ...fields }),
  };
}

/** The class an error was made by; its `name` can be set to anything by whoever threw it. */
function classOf(error: Error): string {
  const made = (Object.getPrototypeOf(error) as { constructor?: { name?: unknown } } | null)
    ?.constructor?.name;
  return typeof made === 'string' && made ? made : 'Error';
}

/** A frame as V8 writes it: `at fn (/path/file.js:1:2)`, `at node:internal/...`, `at file:///...`. */
const FRAME = /^at (?:[^()]+ \()?(?:node:|file:\/\/|\/|[A-Za-z]:\\)[^()]*\)?$/;

/**
 * The stack frames of an error. The stack starts with the message as it was
 * when the error was made, which can run over several lines and even contain
 * lines that look like frames; it is cut off first when it can be found, and
 * only lines shaped like real frames are kept.
 */
function framesOf(error: Error): string {
  const stack = error.stack ?? '';
  const header = String(error);
  const rest = stack.startsWith(header) ? stack.slice(header.length) : stack;
  return rest
    .split('\n')
    .map((line) => line.trim())
    .filter((line) => FRAME.test(line))
    .join(' | ');
}

/**
 * What to log about an error: the class it was made by and its stack frames,
 * never its message. An error from the engine or a library it uses (a zip
 * reader, an XML parser, the formula engine) can quote the file it was
 * reading, and the log must never hold file contents; the line's own message
 * and fields say what the server was doing.
 */
export function errorFields(error: unknown): LogFields {
  if (error instanceof RemoteError) return { ...error.info };
  if (!(error instanceof Error)) return { errorType: typeof error };
  return { ...errorInfo(error) };
}

/** `errorFields` as data, for an error that will be logged in another thread. */
export function errorInfo(error: unknown): ErrorFacts {
  if (error instanceof RemoteError) return error.info;
  if (!(error instanceof Error)) return { errorType: typeof error, stack: '' };
  const facts = { errorType: classOf(error), stack: framesOf(error) };
  return error instanceof ContractBreach ? { ...facts, fields: error.fields.join(', ') } : facts;
}

/** What the log records of an error: its class, its frames, and the fields a breach names. */
export interface ErrorFacts {
  errorType: string;
  stack: string;
  /** the fields a `ContractBreach` names, as a list: names only, never values */
  fields?: string;
}

/**
 * The engine gave the server what the contract says it never gives: a count
 * it requires left out, or not a number. A bug, not anything a file did, so
 * the log names the fields (`errorFields`): names only, never values.
 */
export class ContractBreach extends Error {
  override name = 'ContractBreach';
  constructor(
    what: string,
    readonly fields: string[],
  ) {
    super(`${what} did not give ${fields.join(', ')}`);
  }
}

/** Whether `error` is a `ContractBreach`, here or in an engine worker. */
export const isContractBreach = (error: unknown): boolean =>
  errorInfo(error).errorType === 'ContractBreach';

/**
 * An error thrown in another thread (an engine worker), known here only by
 * its class and stack frames; the log records those, as it would the error itself.
 */
export class RemoteError extends Error {
  override name = 'RemoteError';
  constructor(readonly info: ErrorFacts) {
    super(`${info.errorType} in an engine worker`);
  }
}
