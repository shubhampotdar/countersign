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

/**
 * A file the engine would not write, because Excel or Word would repair it on
 * opening (the package validator, common/validate.ts, found a fault none of
 * the files it was written from had): an edit, a redline or a stamp is
 * refused rather than handed over. An InvalidEditError, so a caller that
 * shows an edit's refusal shows this one too.
 */
export class UnsafeOutputError extends InvalidEditError {
  constructor(
    readonly faults: string[],
    what = 'The file',
    /** why the writer could not keep the file as it was, when it says ("a row edit deletes the header row of the table “T” on “S1”") */
    readonly reason?: string,
  ) {
    super(
      `${what} was not written: ${reason ? `${reason}, and the file written instead` : 'it'} would be repaired on opening (${faults.join('; ')}).`,
    );
    this.name = 'UnsafeOutputError';
  }
}
