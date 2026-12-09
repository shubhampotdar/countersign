/**
 * Checks: small deterministic rules that run on every new version of a change
 * request, like CI on a pull request. They only see parsed models and the diff,
 * never the network, so the same code can run in-process or on a remote VM
 * (see server/checks/BoatDevCheckRunner.ts).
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
  status: 'passed' | 'failed' | 'neutral';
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
