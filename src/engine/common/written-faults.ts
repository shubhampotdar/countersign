/**
 * What a merge found in a file it wrote: the package validator's faults (a
 * fault Excel or Word would repair on opening that none of the files it was
 * written from had), and what it could not merge outside the cells
 * (xlsx/unmodelled.ts). A merge's self-check fails on them.
 *
 * A verdict belongs to one merge, not to the bytes: two merges of different
 * inputs can write the same file, and only one of them may have failed to
 * carry a change. So each merge keeps its own (`WrittenVerdicts`, held by
 * the merge result), and its self-check reads the verdict of the file it is
 * given: never from a store shared by every merge in the process.
 */
import { createHash } from 'node:crypto';
import type { Package } from './archive';
import { UnsafeOutputError } from './errors';
import { validatePackage, type PackageProblem } from './validate';

/** What one merge found in a file it wrote; empty lists when it found nothing. */
export interface WrittenVerdict {
  /** what the merge could not merge outside the cells, one sentence each (workbooks) */
  unmerged: string[];
  /** faults the application would repair on opening that none of the inputs had */
  faults: string[];
  /** with `faults`: what a person can do instead (`cannotMergeYet`) */
  wayThrough?: string;
}

export const NO_VERDICT: WrittenVerdict = Object.freeze({
  unmerged: [],
  faults: [],
}) as WrittenVerdict;

const hashOf = (bytes: Uint8Array): string => createHash('sha256').update(bytes).digest('hex');

/** The bytes each model was read from (a parse notes them): how a self-check knows which written file it holds. */
const readFrom = new WeakMap<object, Uint8Array>();

/** Note the bytes `model` was read from. */
export function noteReadFrom(model: object, bytes: Uint8Array): void {
  readFrom.set(model, bytes);
}

/**
 * The verdicts of the files one merge wrote, by their content. Each merge
 * result holds its own: the merge's inputs are fixed, so the same bytes
 * written again by it carry the same verdict.
 */
export class WrittenVerdicts {
  private readonly byFile = new Map<string, WrittenVerdict>();

  /** Keep the verdict on `bytes`, a file this merge wrote (nothing is kept for a clean one). */
  record(bytes: Uint8Array, verdict: WrittenVerdict): void {
    if (!verdict.unmerged.length && !verdict.faults.length) return;
    const key = hashOf(bytes);
    this.byFile.delete(key);
    this.byFile.set(key, verdict);
    // a merge writes its file a few times at most (preview, merge); a long-held result stays small
    while (this.byFile.size > 8) this.byFile.delete(this.byFile.keys().next().value as string);
  }

  /** This merge's verdict on the file `model` was read from: none for a file it did not write, or wrote clean. */
  of(model: object): WrittenVerdict {
    if (!this.byFile.size) return NO_VERDICT;
    const bytes = readFrom.get(model);
    return (bytes && this.byFile.get(hashOf(bytes))) || NO_VERDICT;
  }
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
