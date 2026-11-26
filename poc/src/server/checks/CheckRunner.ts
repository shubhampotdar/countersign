import type { CheckOutcome, FileKind } from '../../engine/checks/types';

/** A unit of work for a runner: run every applicable check on one version. */
export interface CheckJob {
  crId: number;
  versionId: number;
  kind: FileKind;
  /** Content hashes in the StorageAdapter; a remote runner fetches them itself. */
  baseBlob: string;
  headBlob: string;
}

export interface CheckJobResult {
  key: string;
  name: string;
  outcome: CheckOutcome;
}

/** Executes checks. The POC runs them in-process; production would use VMs. */
export interface CheckRunner {
  readonly name: string;
  run(job: CheckJob): Promise<CheckJobResult[]>;
}
