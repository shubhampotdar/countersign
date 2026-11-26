/**
 * STUB — not used by the POC and never called. Shows where boat.dev plugs in.
 *
 * boat.dev provides cheap VMs. In production each check job would run in an
 * isolated, throw-away VM so that checks can be heavy or untrusted:
 *  - real Excel/LibreOffice recalculation of the merged workbook (catching
 *    differences between our recalculation and Excel's),
 *  - customer-written checks (Python/JS) against their own models,
 *  - long-running scenario/sensitivity runs, PDF rendering, redline export.
 *
 * Flow: POST job (file blob hashes + check list) -> VM boots from a snapshot
 * with the check runtime -> VM streams the blobs from spacefs by hash -> runs
 * the same CheckDefinition code as InProcessCheckRunner -> posts results to a
 * callback URL -> server stores check_runs rows and updates the CR page.
 * Status moves queued -> running -> passed/failed exactly as in the POC.
 */
import type { CheckJob, CheckJobResult, CheckRunner } from './CheckRunner';

export interface BoatDevConfig {
  apiUrl: string;
  token: string;
  image: string; // VM snapshot with the check runtime installed
  callbackUrl: string;
}

export class BoatDevCheckRunner implements CheckRunner {
  readonly name = 'boat.dev VM (not connected)';
  constructor(private readonly config: BoatDevConfig) {}
  async run(_job: CheckJob): Promise<CheckJobResult[]> {
    throw new Error('BoatDevCheckRunner is a stub in this POC');
  }
}
