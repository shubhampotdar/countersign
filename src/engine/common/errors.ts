/**
 * A file the engine will not read, for a reason that is the file's and not a
 * limit's: it is not an Office file, it is damaged, it is built in a way that
 * could mislead or exhaust a reader, or it uses a feature the engine does not
 * support. The message says what was found, in words for the person who
 * uploaded it; it never quotes the file's content.
 */

export type InvalidFileCode =
  /** not a zip archive at all, or an old binary or password-protected Office file */
  | 'not-a-package'
  /** an archive, but not the kind of Office file that was expected */
  | 'wrong-kind'
  /** truncated, inconsistent, or failing its checksums */
  | 'damaged'
  /** built to mislead or exhaust a reader: names leaving the archive, overlapping or duplicated parts, a document type declaration */
  | 'unsafe'
  /** valid, but uses something the engine does not read: encryption, ZIP64, an unusual compression method */
  | 'unsupported';

/**
 * An edit that cannot be applied to the file it names: a row, cell or
 * paragraph that is not there, or one past the edge of a sheet. The message
 * names the edit and says why, for the person who asked for it.
 */
export class InvalidEditError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'InvalidEditError';
  }
}

export class InvalidFileError extends Error {
  constructor(
    readonly code: InvalidFileCode,
    message: string,
    options?: ErrorOptions,
  ) {
    super(message, options);
    this.name = 'InvalidFileError';
  }
}
