/**
 * The one error the server throws on purpose. It carries an error code from
 * the contract (which sets the HTTP status), words a person can act on, and
 * the extra fields some refusals add. Anything else that is thrown is a bug,
 * answered with a 500 that reveals nothing.
 */
import { ERROR_STATUS, type ErrorBody, type ErrorCode } from '../shared/api/common';

export type ErrorExtra = Pick<ErrorBody, 'fields' | 'blockers' | 'conflicts' | 'residue'>;

export class HttpError extends Error {
  override name = 'HttpError';
  readonly status: number;

  constructor(
    readonly code: ErrorCode,
    message: string,
    readonly extra: ErrorExtra = {},
  ) {
    super(message);
    this.status = ERROR_STATUS[code];
  }
}

/** The message of anything thrown, for errors whose wording is safe to pass on (the engine's). */
export function messageOf(error: unknown): string {
  return error instanceof Error ? error.message : String(error);
}
