/**
 * What every workflow operation works with. The operations themselves are
 * plain functions in the files next to this one, grouped by concern; the
 * `Workflow` class in index.ts builds one core and exposes them.
 */
import type { CheckRunner } from '../checks/CheckRunner';
import type { Db } from '../db';
import type { StorageAdapter } from '../storage/StorageAdapter';
import type { ModelCache } from './model-cache';
import type { Records } from './records';

export interface WorkflowCore {
  /** metadata: who changed what, reviews, comments, the event log */
  readonly db: Db;
  /** file contents, by SHA-256 */
  readonly storage: StorageAdapter;
  readonly runner: CheckRunner;
  readonly records: Records;
  readonly models: ModelCache;
}
