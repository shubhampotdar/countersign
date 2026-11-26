/**
 * Evidence pack: the change-control record an auditor or model validator asks
 * for, for one change request. Everything in it is taken from stored records
 * (versions, reviews, checks, the merge record) and identified by SHA-256 of
 * the exact file bytes, so it can be checked against the files themselves.
 */
import { APP_NAME } from '../shared/glossary';
import type { Workflow } from './workflow';

export const EVIDENCE_FORMAT = 'countersign.evidence/1';

export async function buildEvidence(wf: Workflow, crId: number, viewer: string) {
  const db = wf.db;
  const cr = wf.cr(crId);
  const f = wf.file(cr.file_id);
  const w = wf.workspace(cr.workspace_id);
  const d = wf.draft(cr.draft_id);
  const user = (id: string | null | undefined) => {
    if (!id) return null;
    const u = wf.user(id);
    return { id: u.id, name: u.name, title: u.title };
  };
  const vref = (vid: number | null | undefined) => {
    if (!vid) return null;
    const v = wf.version(vid);
    return { id: v.id, label: v.draft_id ? `Draft “${wf.draft(v.draft_id).name}” version ${v.number}` : `Main version ${v.number}`, number: v.number, sha256: v.blob, size: v.size };
  };
  const base = wf.version(d.base_version_id), head = wf.version(d.head_version_id);
  const merge = db.get('SELECT * FROM merges WHERE cr_id = ? AND ok = 1 ORDER BY id DESC LIMIT 1', crId);
  const failedMerges = db.all('SELECT * FROM merges WHERE cr_id = ? AND ok = 0 ORDER BY id', crId);

  // what changed (starting point -> final draft version)
  const diff: any = await wf.compareVersions(base.id, head.id);
  let changes: any;
  if (f.kind === 'xlsx') {
    const cells: any[] = [];
    const structural: any[] = [];
    for (const s of diff.sheets) {
      if (s.status === 'added' || s.status === 'removed' || s.status === 'renamed') structural.push({ kind: `sheet-${s.status}`, sheet: s.newName ?? s.oldName, from: s.oldName });
      for (const st of s.structural) structural.push({ kind: st.kind, sheet: s.newName ?? s.oldName, index: st.index, label: st.label ?? null });
      for (const c of s.changes) {
        if (c.type !== 'input' && c.type !== 'formula') continue;
        cells.push({
          sheet: s.newName, cell: c.newAddr, wasCell: c.oldAddr !== c.newAddr ? c.oldAddr : undefined, label: c.label ?? null,
          type: c.hardcoded ? 'formula replaced by a typed value' : c.type === 'input' ? 'input changed' : 'formula changed',
          before: { value: c.before?.text ?? '', formula: c.before?.formula ? `=${c.before.formula}` : null },
          after: { value: c.after?.text ?? '', formula: c.after?.formula ? `=${c.after.formula}` : null },
        });
      }
    }
    changes = { summary: diff.summary, counts: diff.counts, recalculatedCells: diff.counts.recalc, cells, structural };
  } else {
    const [mb, mh] = await Promise.all([wf.model('docx', base.blob), wf.model('docx', head.blob)]);
    changes = {
      summary: diff.summary, counts: diff.counts,
      paragraphs: diff.blocks.filter((b: any) => b.status !== 'same').map((b: any) => ({
        change: b.status, section: b.section ?? null,
        before: b.oldIndex !== null ? mb.blocks[b.oldIndex].text : null,
        after: b.newIndex !== null ? mh.blocks[b.newIndex].text : null,
      })),
    };
  }

  const impact = await wf.crImpact(crId);
  const rule = cr.status === 'open' ? await wf.impactRule(crId) : null;
  const reviews = db.all('SELECT * FROM reviews WHERE cr_id = ? ORDER BY id', crId).map((r) => ({
    reviewer: user(r.user_id), decision: r.state === 'approved' ? 'approved' : 'changes requested', at: r.created_at, comment: r.body || null,
    reviewedVersion: vref(r.version_id), sha256: r.version_sha, matchesFinalDraft: r.version_sha === head.blob,
    dismissed: !!r.dismissed, dismissedReason: r.dismissed_reason ?? null, dismissedAt: r.dismissed_at ?? null,
  }));
  const checks = db.all('SELECT * FROM check_runs WHERE cr_id = ? ORDER BY id', crId).map((c) => ({
    check: c.name, key: c.check_key, result: c.status, summary: c.summary, findings: c.details ? JSON.parse(c.details) : [],
    ranOn: vref(c.version_id), runner: c.runner, startedAt: c.started_at, completedAt: c.completed_at,
  }));
  const versions = db.all('SELECT * FROM versions WHERE draft_id = ? ORDER BY number', d.id).map((v) => ({
    version: v.number, author: user(v.author_id), at: v.created_at, message: v.message,
    how: v.source === 'editor' ? 'edited in the browser' : 'uploaded', originalFileName: v.original_name ?? null, sha256: v.blob, size: v.size,
  }));
  const events = db.all('SELECT * FROM events WHERE cr_id = ? ORDER BY id', crId).map((e) => ({ at: e.created_at, by: user(e.actor_id), event: e.type, data: e.data ? JSON.parse(e.data) : {} }));
  const threads = db.all('SELECT * FROM comments WHERE cr_id = ? AND parent_id IS NULL', crId);

  return {
    format: EVIDENCE_FORMAT,
    generatedAt: new Date().toISOString(),
    generatedBy: user(viewer),
    generator: `${APP_NAME} proof of concept`,
    changeRequest: {
      number: cr.number, title: cr.title, reason: cr.description || null, status: cr.status,
      workspace: w.name, file: f.name, fileType: f.kind,
      author: user(cr.author_id), openedAt: cr.created_at, mergedAt: cr.merged_at ?? null, mergedBy: user(cr.merged_by),
      draft: d.name,
    },
    fileHashes: {
      algorithm: 'SHA-256 of the exact file bytes',
      startingPoint: vref(base.id),
      finalDraftVersion: vref(head.id),
      mainBeforeMerge: merge ? vref(merge.main_version_id) : null,
      mergedMain: merge ? vref(merge.merged_version_id) : null,
    },
    whatChanged: changes,
    keyOutputImpact: impact ? {
      comparison: `${impact.from} → ${impact.to}`,
      outputs: impact.rows.map((r: any) => ({ output: r.label, cell: r.after ? `${r.after.sheet}!${r.after.addr}` : r.before ? `${r.before.sheet}!${r.before.addr}` : null, before: r.before?.text ?? null, after: r.after?.text ?? null, change: r.deltaText, bps: r.bps })),
      note: impact.note ?? null,
    } : null,
    rules: {
      requiredApprovals: w.required_approvals, checksMustPass: !!w.require_checks, approvalsDismissedOnNewVersion: !!w.dismiss_stale_approvals,
      impactRule: w.impact_bps && w.impact_approver ? `A move of more than ${w.impact_bps} bps in a percentage key output needs approval from ${wf.user(w.impact_approver).name}` : null,
      impactRuleTriggeredBy: (impact?.rows ?? []).filter((r: any) => w.impact_bps && r.kind === 'percent' && r.bps !== null && Math.abs(r.bps) > w.impact_bps).map((r: any) => `${r.label} ${r.deltaText}`),
      impactRuleSatisfied: rule ? rule.satisfied : undefined,
    },
    versions,
    reviews,
    checks,
    conflicts: merge ? JSON.parse(merge.decisions ?? '[]').map((c: any) => ({
      location: c.sheet && c.sheet !== 'Document' ? `${c.sheet} · ${c.location}` : c.location, label: c.label ?? null, problem: c.description,
      startingPoint: c.base ?? null, main: c.main ?? null, draft: c.branch ?? null, decision: c.choice, decidedBy: user(c.decidedBy), decidedAt: merge.created_at,
    })) : [],
    merge: merge ? {
      at: merge.created_at, by: user(merge.merged_by),
      writer: merge.writer === 'patch' ? 'patched Main’s file in place (untouched content byte-for-byte unchanged)' : merge.writer === 'copy' ? 'Main had not moved: the final draft version became Main unchanged' : 'rebuilt the file (some content may not survive)',
      notices: JSON.parse(merge.notices ?? '[]'),
      selfCheck: JSON.parse(merge.self_check ?? 'null'),
      refusedAttempts: failedMerges.map((m) => ({ at: m.created_at, by: user(m.merged_by), residue: JSON.parse(m.self_check ?? '{}').residue ?? [] })),
    } : null,
    comments: { threads: threads.length, resolved: threads.filter((t) => t.resolved).length },
    auditTrail: events,
  };
}
