/**
 * The package validator (src/engine/common/validate.ts) as the tests use it:
 * the problems a written file has that the files it was written from do not.
 * A #REF! is allowed only when the write said so in a notice (the cells it
 * named were deleted).
 */
import { validatePackage, type PackageProblem } from '../../../src/engine/common/validate';
import { UnsafeOutputError } from '../../../src/engine/common/errors';

const key = (problem: PackageProblem): string => `${problem.where}\u0000${problem.message}`;

const known = new WeakMap<Uint8Array, Set<string>>();

function problemsOf(bytes: Uint8Array): Set<string> {
  let found = known.get(bytes);
  if (!found) {
    found = new Set(validatePackage(bytes, { cells: true }).map(key));
    known.set(bytes, found);
  }
  return found;
}

/** What `written` gets wrong that none of `from` already did, as "where: message". */
export function newProblems(
  written: Uint8Array,
  from: Uint8Array[] = [],
  notices: readonly string[] = [],
): string[] {
  const before = from.map(problemsOf);
  const refSaid = notices.some((notice) => notice.includes('#REF!'));
  return validatePackage(written, { cells: true })
    .filter((problem) => !before.some((set) => set.has(key(problem))))
    .filter((problem) => problem.kind !== 'ref' || !refSaid)
    .map((problem) => `${problem.where}: ${problem.message}`);
}

/**
 * A row edit's outcome: the file written, or null when it was refused
 * because the rebuild that would have written it drops an Excel table that
 * formulas use (decision 7: no file Excel repairs leaves the engine), the
 * reason being one of `allowed` and each fault one of `faults`.
 */
export async function writtenOrRefused<T>(
  write: Promise<T>,
  allowed: RegExp = /the table/,
  faults: RegExp = /names no table of the workbook/,
): Promise<T | null> {
  try {
    return await write;
  } catch (error) {
    if (
      error instanceof UnsafeOutputError &&
      allowed.test(error.reason ?? '') &&
      error.faults.every((fault) => faults.test(fault))
    )
      return null;
    throw error;
  }
}
