/**
 * Wiring. To move to production infrastructure, swap the adapters here:
 *   new SpacefsStorage({...})      instead of LocalBlobStorage     (storage/SpacefsStorage.ts)
 *   new BoatDevCheckRunner({...})  instead of InProcessCheckRunner (checks/BoatDevCheckRunner.ts)
 */
import path from 'node:path';
import { InProcessCheckRunner } from './checks/InProcessCheckRunner';
import { DATA_DIR, Db } from './db';
import { LocalBlobStorage } from './storage/LocalBlobStorage';
import { ModelCache } from './workflow/model-cache';
import { Workflow } from './workflow';

export interface Services {
  db: Db;
  storage: LocalBlobStorage;
  runner: InProcessCheckRunner;
  wf: Workflow;
}

export function createServices(dbFile?: string): Services {
  const db = new Db(dbFile);
  const storage = new LocalBlobStorage(path.join(DATA_DIR, 'blobs'));
  // the in-process runner reads models through the same cache the workflow uses
  const models = new ModelCache(storage);
  const runner = new InProcessCheckRunner((kind, blob) => models.get(kind, blob));
  const wf = new Workflow(db, storage, runner, models);
  return { db, storage, runner, wf };
}
