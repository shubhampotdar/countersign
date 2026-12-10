/**
 * What the package validator found in a file the engine wrote that none of
 * the files it was written from had: a fault Excel or Word would repair on
 * opening. Such a file must not leave the engine: an edit that would write
 * one is refused, and a merge's self-check fails on its output (each engine's
 * parse attaches what is kept here to the model it reads, by the file's
 * content hash).
 */
import { createHash } from 'node:crypto';
import type { Package } from './archive';
import { UnsafeOutputError } from './errors';
import { validatePackage, type PackageProblem } from './validate';

const hashOf = (bytes: Uint8Array): string => createHash('sha256').update(bytes).digest('hex');

/** The latest written files' faults (a few: the check reads each soon after the write). */
const faultsByFile = new Map<string, { faults: string[]; way?: string }>();
const KEPT_FILES = 32;

/** Keep what the validator found in `bytes`, a file the engine wrote. */
export function rememberFaults(
  bytes: Uint8Array,
  faults: string[],
  /** what a person can do instead, when the change that led to the faults is one the engine cannot merge yet */
  way?: string,
): void {
  const key = hashOf(bytes);
  faultsByFile.delete(key);
  faultsByFile.set(key, way ? { faults, way } : { faults });
  while (faultsByFile.size > KEPT_FILES)
    faultsByFile.delete(faultsByFile.keys().next().value as string);
}

/** What the validator found in a file the engine wrote; empty for any other file. */
export function faultsOf(bytes: Uint8Array): string[] {
  if (!faultsByFile.size) return [];
  return faultsByFile.get(hashOf(bytes))?.faults ?? [];
}

/** What a person can do instead, kept with a written file's faults (`rememberFaults`). */
export function wayThroughOf(bytes: Uint8Array): string | undefined {
  if (!faultsByFile.size) return undefined;
  return faultsByFile.get(hashOf(bytes))?.way;
}

/**
 * The words for a change the engine cannot merge yet (`change`, as
 * "inserting or deleting columns on “Data”"): what it is, and the way through.
 */
export const cannotMergeYet = (change: string): string =>
  `${change.charAt(0).toUpperCase()}${change.slice(1)} cannot be merged by Countersign yet. Make the change in Excel on top of Main as it is now, and propose that file instead.`;

/** The self-check's line for each. The way through, when there is one, is its own field (`SelfCheckResult.wayThrough`). */
export const faultResidue = (faults: readonly string[], app: 'Excel' | 'Word'): string[] =>
  faults.map((fault) => `${app} would repair the merged file on opening: ${fault}`);

const problemKey = (problem: PackageProblem): string => `${problem.where}\u0000${problem.message}`;

/**
 * Refuse a written file (a redline, a stamped copy) holding a fault Excel or
 * Word would repair that none of `inputs` had.
 */
export function refuseNewFaults(
  inputs: Array<Uint8Array | Package>,
  written: Uint8Array,
  /** how the files are read: as the kind's reader reads them, the parts no reader parses carried as bytes */
  read: (bytes: Uint8Array) => Package,
  what: string,
): void {
  const before = new Set(
    inputs.flatMap((input) =>
      validatePackage(input instanceof Uint8Array ? read(input) : input).map(problemKey),
    ),
  );
  const found = validatePackage(read(written))
    .filter((problem) => problem.kind === 'package' && !before.has(problemKey(problem)))
    .map((problem) => `${problem.where}: ${problem.message}`);
  if (found.length) throw new UnsafeOutputError(found, what);
}
