/**
 * What every workflow operation works with. The operations themselves are
 * plain functions in the files next to this one, grouped by concern; the
 * `Workflow` class in index.ts builds one core and exposes them.
 */
import type { BlobStore } from '../blobs/blob-store';
import type { Db } from '../db';
import type { Logger } from '../log';
import type { EngineWork } from '../work/engine-work';
import type { Records } from './records';
import type { Results } from './results';

export interface WorkflowCore {
  /** metadata: who changed what, reviews, comments, the event log */
  readonly db: Db;
  /** file contents, by SHA-256 */
  readonly blobs: BlobStore;
  readonly records: Records;
  /** reading, comparing, merging and writing files, in workers (D12) */
  readonly engine: EngineWork;
  /** results of engine work, cached by their arguments (D13) */
  readonly results: Results;
  readonly log: Logger;
}
