/**
 * The one error the server throws on purpose. It carries an error code from
 * the contract (which sets the HTTP status), words a person can act on, and
 * the extra fields some refusals add. Anything else that is thrown is a bug,
 * answered with a 500 that reveals nothing.
 */
import { EngineLimitError, InvalidEditError, InvalidFileError } from '../engine';
import { ERROR_STATUS, type ErrorBody, type ErrorCode } from '../shared/api/common';

export type ErrorExtra = Pick<ErrorBody, 'fields' | 'blockers' | 'conflicts' | 'residue'>;

export interface HttpErrorOptions extends ErrorOptions {
  /** for a 429: when the client may try again, sent as Retry-After */
  retryAfterSeconds?: number;
}

export class HttpError extends Error {
  override name = 'HttpError';
  readonly status: number;
  readonly retryAfterSeconds: number | undefined;

  /** `options.cause`: what went wrong underneath, logged by type and stack but never shown. */
  constructor(
    readonly code: ErrorCode,
    message: string,
    readonly extra: ErrorExtra = {},
    options?: HttpErrorOptions,
  ) {
    super(message, options);
    this.status = ERROR_STATUS[code];
    this.retryAfterSeconds = options?.retryAfterSeconds;
  }
}

/** The message of anything thrown, for errors whose wording is safe to pass on. */
export function messageOf(error: unknown): string {
  return error instanceof Error ? error.message : String(error);
}

/**
 * The engine's refusal of a file, in its own words, which are written for the
 * person who sent the file and never quote it: over a limit (413), not a
 * readable Office file, or an edit naming something the file lacks (400).
 * Anything else, or nothing, is undefined.
 */
export function engineRefusal(error: unknown): HttpError | undefined {
  if (error instanceof EngineLimitError) return new HttpError('too_large', error.message);
  if (error instanceof InvalidFileError || error instanceof InvalidEditError)
    return new HttpError('invalid_request', error.message);
  return undefined;
}

/**
 * The answer to a file that could not be read: the engine's refusal, or for
 * anything else it threw (whose message may quote the file), `fallback`.
 */
export function unreadableFile(error: unknown, fallback: string): HttpError {
  return engineRefusal(error) ?? new HttpError('invalid_request', fallback, {}, { cause: error });
}
