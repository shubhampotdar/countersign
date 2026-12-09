/**
 * The one error type the workflow raises on purpose. The API answers it as
 * `{ error: message, ...extra }` with `status`; anything else is a 500.
 */
export class HttpError extends Error {
  constructor(
    readonly status: number,
    message: string,
    /** extra fields for the client, e.g. the blockers that stopped a merge */
    readonly extra?: Record<string, unknown>,
  ) {
    super(message);
  }
}

/** The message of anything thrown, for wrapping a library error in an HttpError. */
export function messageOf(error: unknown): string {
  return error instanceof Error ? error.message : String(error);
}
