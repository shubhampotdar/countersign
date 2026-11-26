import path from 'node:path';
import { Db, DATA_DIR } from './db';
import { LocalBlobStorage } from './storage/LocalBlobStorage';
import { InProcessCheckRunner } from './checks/InProcessCheckRunner';
import { Workflow } from './workflow';
import { registerEngine } from '../engine';
import { docxEngine } from '../engine/docx';

/**
 * Wiring. To move to production infrastructure, swap the adapters here:
 *   new SpacefsStorage({...})      instead of LocalBlobStorage   (storage/SpacefsStorage.ts)
 *   new BoatDevCheckRunner({...})  instead of InProcessCheckRunner (checks/BoatDevCheckRunner.ts)
 */
export function createServices(dbFile?: string) {
  registerEngine(docxEngine);
  const db = new Db(dbFile);
  const storage = new LocalBlobStorage(path.join(DATA_DIR, 'blobs'));
  let wf: Workflow;
  const runner = new InProcessCheckRunner((kind, blob) => wf.model(kind, blob));
  wf = new Workflow(db, storage, runner);
  return { db, storage, runner, wf };
}
