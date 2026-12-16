/**
 * The one error the server throws on purpose. It carries an error code from
 * the contract (which sets the HTTP status), words a person can act on, and
 * the extra fields some refusals add. Anything else that is thrown is a bug,
 * answered with a 500 that reveals nothing.
 */
import { ERROR_STATUS, type ErrorBody, type ErrorCode } from '../shared/api/common';

export type ErrorExtra = Pick<
  ErrorBody,
  | 'fields'
  | 'fieldCount'
  | 'blockers'
  | 'conflicts'
  | 'conflictCount'
  | 'residue'
  | 'residueCount'
  | 'reason'
  | 'extensions'
>;

export interface HttpErrorOptions extends ErrorOptions {
  /** for a 429: when the client may try again, sent as Retry-After */
  retryAfterSeconds?: number;
  /** a refused merge: the kind of each thing that stopped it, for the audit; never sent */
  kinds?: readonly string[];
}

export class HttpError extends Error {
  override name = 'HttpError';
  readonly status: number;
  readonly retryAfterSeconds: number | undefined;
  readonly extra: ErrorExtra;
  readonly kinds: readonly string[];

  /** `options.cause`: what went wrong underneath, logged by type and stack but never shown. */
  constructor(
    readonly code: ErrorCode,
    message: string,
    extra: ErrorExtra = {},
    options?: HttpErrorOptions,
  ) {
    super(message, options);
    this.status = ERROR_STATUS[code];
    this.retryAfterSeconds = options?.retryAfterSeconds;
    this.kinds = options?.kinds ?? [];
    // every 409 says which conflict it is
    this.extra = code === 'conflict' ? { reason: 'other', ...extra } : extra;
  }
}

/**
 * The engine's refusal of a file, as an engine task reports it (work/), in
 * words written for the person who sent the file that never quote it: over a
 * limit (413), not a readable Office file, or an edit naming something the
 * file lacks (400).
 */
export class Refusal extends HttpError {
  override name = 'Refusal';
}

/** The error, when it is the engine's refusal of a file; else undefined. */
export function engineRefusal(error: unknown): HttpError | undefined {
  return error instanceof Refusal ? error : undefined;
}
