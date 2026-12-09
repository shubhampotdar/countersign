/**
 * Prints every change request in a database (diff summary, checks, merge state
 * or merge record, and key-output impact), then every version of every file
 * with how it was written and whether its chart survived.
 *
 *   COUNTERSIGN_DATA=<data folder> npx tsx scripts/dev/inspect-db.ts
 */
import JSZip from 'jszip';
import { loadConfig } from '../../src/server/config';
import type { ChangeRequestRow } from '../../src/server/db/tables/change-requests';
import { createLogger } from '../../src/server/log';
import { openServices } from '../../src/server/services';

const { db, wf, blobs } = openServices(loadConfig(), createLogger('warn'));

async function mergeState(cr: ChangeRequestRow): Promise<string> {
  if (cr.status === 'open') {
    const plan = await wf.computeMerge(cr.id);
    const { blockers } = await wf.allBlockers(cr.id);
    const planned = await wf.plannedWriter(cr.id);
    const conflicts = plan.conflicts
      .map((conflict) => `${conflict.kind}@${conflict.sheet}!${conflict.location}`)
      .join('; ');
    const writer = planned?.writer ?? '(after decisions)';
    return `mainMoved=${plan.mainMoved} conflicts=${conflicts}\n   writer=${writer} blockers=${blockers.join(' | ')}`;
  }
  if (cr.status === 'merged') {
    const merge = db.merges.succeeded(cr.id);
    return `merge: writer=${merge?.writer} selfcheck=${merge?.self_check}`;
  }
  return '';
}

const workspaces = db.workspaces.all();
// oldest first
const changeRequests = workspaces.flatMap((w) => db.changeRequests.inWorkspace(w.id));
changeRequests.sort((a, b) => a.id - b.id);
for (const cr of changeRequests) {
  const draft = wf.draft(cr.draft_id);
  const diff = await wf.compareVersions(draft.base_version_id, draft.head_version_id);
  const checks = wf
    .latestChecks(cr.id, draft.head_version_id)
    .map((check) => `${check.name}:${check.status}`)
    .join(', ');
  const impact = await wf.crImpact(cr.id);
  const impactText = (impact?.rows ?? [])
    .map((row) => `${row.label}: ${row.before?.text} -> ${row.after?.text} (${row.deltaText})`)
    .join('; ');
  console.log(
    `#${cr.number} [${cr.status}] ${cr.title}\n   ${diff.summary}\n   checks: ${checks}\n   ${await mergeState(cr)}\n   impact[${impact?.mode ?? '-'}]: ${impactText}`,
  );
}

for (const file of workspaces.flatMap((w) => db.files.inWorkspace(w.id))) {
  for (const version of db.versions.allOf(file.id)) {
    const zip = await JSZip.loadAsync(await blobs.get(version.blob));
    const charts = Object.keys(zip.files).filter((name) => name.includes('charts/chart')).length;
    const where = version.draft_id ? `draft${version.draft_id}` : 'main';
    console.log(
      `${file.name} ${where} v${version.number} source=${version.source} write=${version.write_mode} charts=${charts}`,
    );
  }
}
