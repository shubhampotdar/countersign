/**
 * How the app reads a check's status. Statuses can be added on the server before this build knows
 * them (the engine is adding "not-run" for work too large to do), so the status is read as text:
 * only "passed" is a pass, and anything unknown is said in its own words and counts against the
 * merge like a check that did not pass.
 */
import type { CheckRun } from '../../../shared/api/change-requests';

/** passed and failed; running; neutral (no verdict either way); or a status this build does not know */
export type CheckVerdict = 'passed' | 'failed' | 'running' | 'neutral' | 'other';

const KNOWN: Record<string, CheckVerdict> = {
  passed: 'passed',
  failed: 'failed',
  running: 'running',
  neutral: 'neutral',
};

export function verdictOf(status: string): CheckVerdict {
  return KNOWN[status] ?? 'other';
}

const WORDS: Record<Exclude<CheckVerdict, 'other'>, string> = {
  passed: 'Passed',
  failed: 'Failed',
  running: 'Running',
  neutral: 'No verdict',
};

/** The status in words: "Passed", or for one this build does not know, its own text ("Not run"). */
export function statusWords(status: string): string {
  const verdict = verdictOf(status);
  if (verdict !== 'other') return WORDS[verdict];
  const text = status.replaceAll(/[-_]+/g, ' ').trim();
  return text ? text.charAt(0).toUpperCase() + text.slice(1) : 'Unknown';
}

/** What a set of checks adds up to, for a verdict beside them. */
export interface CheckTally {
  failed: number;
  running: number;
  /** checks that neither passed nor failed and are not running: they did not run, or are unknown */
  unsettled: CheckRun[];
  /** every check passed or gave no verdict */
  allPassing: boolean;
}

export function tallyChecks(checks: readonly CheckRun[]): CheckTally {
  const verdicts = checks.map((check) => verdictOf(check.status));
  const failed = verdicts.filter((v) => v === 'failed').length;
  const running = verdicts.filter((v) => v === 'running').length;
  const unsettled = checks.filter((_, i) => verdicts[i] === 'other');
  return {
    failed,
    running,
    unsettled,
    allPassing: verdicts.every((v) => v === 'passed' || v === 'neutral'),
  };
}
