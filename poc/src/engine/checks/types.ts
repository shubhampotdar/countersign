/**
 * Checks: small deterministic rules that run on every new version of a change
 * request, like CI on a pull request. They only see parsed models and the diff,
 * never the network, so they can run in-process (POC) or on a remote VM
 * (production, see server/checks/BoatDevCheckRunner.ts) with the same code.
 */
export type FileKind = 'xlsx' | 'docx';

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

export interface CheckDefinition<M = any, D = any> {
  key: string;
  name: string;
  description: string;
  kinds: FileKind[];
  run(input: CheckInput<M, D>): CheckOutcome;
}
