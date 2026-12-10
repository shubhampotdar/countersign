/**
 * Why a value check could not run on a version the app wrote without
 * recalculating some formulas, and what fixes it, in the server's words: the
 * check's summary and the merge blocker say the same. A copy saved by Excel
 * holds Excel's values and no such list, so uploading one lets the checks run.
 */
import type { CheckFinding } from '../../engine';
import type { VersionRow } from '../db/tables/versions';
import { plural } from '../text';

/** At most this many cells are named; the rest are counted. */
const SHOWN = 5;

export interface StaleCells {
  cells: string[];
  /** what to do, as a sentence */
  advice: string;
}

const cellsOf = (version: VersionRow): string[] =>
  version.notRecalculated ? (JSON.parse(version.notRecalculated) as string[]) : [];

/** The cells not recalculated in a change request's versions, or null when there are none. */
export function staleCells(base: VersionRow, head: VersionRow): StaleCells | null {
  const inHead = cellsOf(head);
  if (inHead.length)
    return {
      cells: inHead,
      advice: 'Open the draft in Excel, save it, and upload it as a new version.',
    };
  const inBase = cellsOf(base);
  if (inBase.length)
    return {
      cells: inBase,
      advice:
        'They are in the version of Main this draft started from: open Main in Excel, save it, and merge that copy through a change request of its own.',
    };
  return null;
}

/** "1 formula was not recalculated (Rent!B2)". */
function because(stale: StaleCells): string {
  const named = stale.cells.slice(0, SHOWN).join(', ');
  const more = stale.cells.length > SHOWN ? `, and ${stale.cells.length - SHOWN} more` : '';
  const verb = stale.cells.length === 1 ? 'was' : 'were';
  return `${plural(stale.cells.length, 'formula')} ${verb} not recalculated (${named}${more})`;
}

/** A not-run check's summary, when the cells not recalculated are why. */
export function staleSummary(stale: StaleCells): string {
  return `This check could not run because ${because(stale)}. ${stale.advice}`;
}

/** The end of the blocker, the same however many checks it counts. */
export function staleReason(stale: StaleCells): string {
  return `could not run because ${because(stale)}. ${stale.advice}`;
}

/** One blocker for every check that could not run for that reason. */
export function staleBlocker(stale: StaleCells, checks: number): string {
  return `${plural(checks, 'check')} ${staleReason(stale)}`;
}

/** "Rent!B1" or "'My Sheet'!C4" as its sheet and address. */
function cellOf(ref: string): { sheet: string; addr: string } {
  const bang = ref.lastIndexOf('!');
  const name = ref.slice(0, bang);
  const sheet = /^'.*'$/.test(name) ? name.slice(1, -1).replaceAll("''", "'") : name;
  return { sheet, addr: ref.slice(bang + 1) };
}

/** Each cell not recalculated as a finding, with its sheet and address. */
export function staleFindings(stale: StaleCells): CheckFinding[] {
  return stale.cells.map((ref) => ({
    location: ref,
    ...cellOf(ref),
    message: 'This formula was not recalculated: it shows the value it had before the change.',
  }));
}

/**
 * A check's outcome as kept: one that could not run because of the cells not
 * recalculated says so in the server's words and lists the cells.
 */
export function explainOutcome<
  T extends { status: string; summary: string; findings: CheckFinding[] },
>(outcome: T, stale: StaleCells | null): T {
  const summary = explainNotRun(outcome, stale);
  if (summary === outcome.summary || !stale) return outcome;
  return { ...outcome, summary, findings: staleFindings(stale) };
}

/**
 * The summary to keep for a check's outcome: the engine names the cells it
 * found marked, so a not-run outcome naming one of them is explained here.
 */
export function explainNotRun(
  outcome: { status: string; summary: string },
  stale: StaleCells | null,
): string {
  if (outcome.status !== 'not-run' || !stale) return outcome.summary;
  return stale.cells.some((cell) => outcome.summary.includes(cell))
    ? staleSummary(stale)
    : outcome.summary;
}
