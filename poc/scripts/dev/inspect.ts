/** Dev helper: print every change request with its diff summary, checks, merge state and impact. */
import JSZip from 'jszip';
import { createServices } from '../../src/server/services';
const { db, wf, storage } = createServices();
for (const cr of db.all('SELECT * FROM change_requests ORDER BY id')) {
  const d = wf.draft(cr.draft_id);
  const diff: any = await wf.compareVersions(d.base_version_id, d.head_version_id);
  const checks = wf.latestChecks(cr.id, d.head_version_id).map((c) => `${c.name}:${c.status}`).join(', ');
  let extra = '';
  if (cr.status === 'open') {
    const m = await wf.computeMerge(cr.id);
    const b = await wf.allBlockers(cr.id);
    const w = await wf.plannedWriter(cr.id);
    extra = `mainMoved=${m.mainMoved} conflicts=${m.conflicts.map((c) => `${c.kind}@${c.sheet}!${c.location}`).join('; ')}\n   writer=${w?.writer ?? '(after decisions)'} blockers=${b.blockers.join(' | ')}`;
  } else if (cr.status === 'merged') {
    const mg = db.get('SELECT * FROM merges WHERE cr_id = ? AND ok = 1', cr.id);
    extra = `merge: writer=${mg?.writer} selfcheck=${mg?.self_check}`;
  }
  const imp: any = await wf.crImpact(cr.id);
  const impText = imp ? imp.rows.map((r: any) => `${r.label}: ${r.before?.text} -> ${r.after?.text} (${r.deltaText})`).join('; ') : '';
  console.log(`#${cr.number} [${cr.status}] ${cr.title}\n   ${diff.summary}\n   checks: ${checks}\n   ${extra}\n   impact[${imp?.mode ?? '-'}]: ${impText}`);
}
for (const f of db.all('SELECT * FROM files')) {
  const vs = db.all('SELECT * FROM versions WHERE file_id = ? ORDER BY id', f.id);
  for (const v of vs) {
    const zip = await JSZip.loadAsync(await storage.get(v.blob));
    const charts = Object.keys(zip.files).filter((n) => n.includes('charts/chart')).length;
    console.log(`${f.name} ${v.draft_id ? `draft${v.draft_id}` : 'main'} v${v.number} source=${v.source} write=${v.write_mode} charts=${charts}`);
  }
}
