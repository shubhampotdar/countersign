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

/**
 * What to log about an error: its type, and its stack without the message
 * line, which can quote whatever the failing code was reading.
 */
export function errorFields(error: unknown): LogFields {
  if (!(error instanceof Error)) return { errorType: typeof error };
  const frames = (error.stack ?? '')
    .split('\n')
    .filter((line) => line.trimStart().startsWith('at '))
    .map((line) => line.trim())
    .join(' | ');
  return { errorType: error.name, stack: frames };
}
