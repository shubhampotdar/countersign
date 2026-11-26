/** Dev: time each workflow step the change-request page needs (run with COUNTERSIGN_DATA set). */
import { createServices } from '../../src/server/services';

const { wf } = createServices();
const id = Number(process.argv[2] ?? 19);
const time = async (label: string, fn: () => unknown) => {
  const t0 = performance.now();
  await fn();
  console.log(`${label.padEnd(22)} ${(performance.now() - t0).toFixed(0)} ms`);
};
for (const pass of [1, 2]) {
  console.log(`-- pass ${pass}, CR ${id}`);
  const cr = wf.cr(id), d = wf.draft(cr.draft_id);
  await time('compareVersions', () => wf.compareVersions(d.base_version_id, d.head_version_id));
  await time('computeMerge', () => wf.computeMerge(id));
  await time('crImpact', () => wf.crImpact(id));
  await time('impactRule', () => wf.impactRule(id));
  await time('allBlockers', () => wf.allBlockers(id));
  await time('plannedWriter', () => wf.plannedWriter(id));
  await time('interactions', () => wf.interactions(id));
}
