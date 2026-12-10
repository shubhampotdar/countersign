/**
 * Checks: small deterministic rules that run on every new version of a change
 * request, like CI on a pull request. They only see parsed models and the diff,
 * never the network or the file system, so they run wherever the engine runs.
 */
import type { FileKind } from '../types';

export type { FileKind };

export interface CheckFinding {
  /** Human location, e.g. "Cash Flow!F12" or "Paragraph 14". */
  location: string;
  message: string;
  sheet?: string;
  addr?: string;
  block?: number;
}

export interface CheckOutcome {
  /**
   * not-run: the check did not look, because what it reads could not be
   * relied on (for a workbook beyond the formula budget, its formula values);
   * `summary` then says why in one sentence and `findings` is empty
   */
  status: 'passed' | 'failed' | 'neutral' | 'not-run';
  summary: string;
  findings: CheckFinding[];
}

export interface CheckInput<M = unknown, D = unknown> {
  kind: FileKind;
  base: M;
  head: M;
  diff: D;
}

export interface CheckDefinition<M, D> {
  key: string;
  name: string;
  description: string;
  kinds: FileKind[];
  run(input: CheckInput<M, D>): CheckOutcome;
}
