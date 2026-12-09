/**
 * Times each workflow step the change-request page needs, twice: cold, then
 * with the model cache warm.
 *
 *   COUNTERSIGN_DATA=<data folder> npx tsx scripts/dev/profile-cr.ts <change request id>
 */
import { loadConfig } from '../../src/server/config';
import { createLogger } from '../../src/server/log';
import { openServices } from '../../src/server/services';

const LABEL_WIDTH = 22;

const id = Number(process.argv[2]);
if (!Number.isInteger(id)) {
  console.error('Usage: npx tsx scripts/dev/profile-cr.ts <change request id>');
  process.exit(1);
}
const { wf } = openServices(loadConfig(), createLogger('warn'));

async function time(label: string, step: () => unknown): Promise<void> {
  const started = performance.now();
  await step();
  console.log(`${label.padEnd(LABEL_WIDTH)} ${(performance.now() - started).toFixed(0)} ms`);
}

for (const pass of [1, 2]) {
  console.log(`-- pass ${pass}, CR ${id}`);
  const draft = wf.draft(wf.cr(id).draft_id);
  await time('compareVersions', () =>
    wf.compareVersions(draft.base_version_id, draft.head_version_id),
  );
  await time('computeMerge', () => wf.computeMerge(id));
  await time('crImpact', () => wf.crImpact(id));
  await time('impactRule', () => wf.impactRule(id));
  await time('allBlockers', () => wf.allBlockers(id));
  await time('plannedWriter', () => wf.plannedWriter(id));
  await time('interactions', () => wf.interactions(id));
}
