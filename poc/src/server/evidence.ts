/**
 * Evidence pack: the change-control record an auditor or model validator asks
 * for, for one change request. Everything in it is taken from stored records
 * (versions, reviews, checks, the merge record) and identified by SHA-256 of
 * the exact file bytes, so it can be checked against the files themselves.
 */
import type {
  BlockDiff,
  CellChange,
  DocDiff,
  DocModel,
  OutputImpact,
  SelfCheckResult,
  WorkbookDiff,
} from '../engine';
import { APP_NAME } from '../shared/glossary';
import type {
  CheckRunRow,
  CommentRow,
  EventRow,
  MergeRow,
  ReviewRow,
  VersionRow,
  WorkspaceRow,
} from './rows';
import type { ImpactReport, Workflow } from './workflow';
import type { MergeDecision } from './workflow/merge';

export const EVIDENCE_FORMAT = 'countersign.evidence/1';

const WRITER_DESCRIPTIONS: Record<string, string> = {
  patch: 'patched Main’s file in place (untouched content byte-for-byte unchanged)',
  copy: 'Main had not moved: the final draft version became Main unchanged',
  rebuild: 'rebuilt the file (some content may not survive)',
};

interface PersonRef {
  id: string;
  name: string;
  title: string;
}

interface VersionRef {
  id: number;
  label: string;
  number: number;
  sha256: string;
  size: number;
}

function cellEntry(sheet: string | undefined, c: CellChange) {
  let type = c.type === 'input' ? 'input changed' : 'formula changed';
  if (c.hardcoded) type = 'formula replaced by a typed value';
  return {
    sheet,
    cell: c.newAddr,
    wasCell: c.oldAddr !== c.newAddr ? c.oldAddr : undefined,
    label: c.label ?? null,
    type,
    before: {
      value: c.before?.text ?? '',
      formula: c.before?.formula ? `=${c.before.formula}` : null,
    },
    after: {
      value: c.after?.text ?? '',
      formula: c.after?.formula ? `=${c.after.formula}` : null,
    },
  };
}

/** Typed-in and formula changes cell by cell, and structural changes; recalculated values are only counted. */
function workbookChanges(diff: WorkbookDiff) {
  const cells = [];
  const structural = [];
  for (const s of diff.sheets) {
    const sheet = s.newName ?? s.oldName;
    if (s.status === 'added' || s.status === 'removed' || s.status === 'renamed')
      structural.push({ kind: `sheet-${s.status}`, sheet, from: s.oldName });
    for (const st of s.structural)
      structural.push({ kind: st.kind, sheet, index: st.index, label: st.label ?? null });
    for (const c of s.changes)
      if (c.type === 'input' || c.type === 'formula') cells.push(cellEntry(s.newName, c));
  }
  return {
    summary: diff.summary,
    counts: diff.counts,
    recalculatedCells: diff.counts.recalc,
    cells,
    structural,
  };
}

function changeOf(b: BlockDiff): string {
  if (!b.move) return b.status;
  return b.move.edited ? 'moved and edited' : 'moved';
}

/** Changed paragraphs with their text before and after. A move is listed once, at its new place. */
function documentChanges(diff: DocDiff, before: DocModel, after: DocModel) {
  const textBefore = (b: BlockDiff): string | null => {
    if (b.oldIndex !== null) return before.blocks[b.oldIndex]?.text ?? null;
    // the inserted half of a move: the old text is at the deleted half
    const from = b.move?.from;
    const oldIndex = from === undefined ? null : diff.blocks[from]?.oldIndex;
    if (oldIndex === null || oldIndex === undefined) return null;
    return before.blocks[oldIndex]?.text ?? null;
  };
  return {
    summary: diff.summary,
    counts: diff.counts,
    paragraphs: diff.blocks
      .filter((b) => b.status !== 'same' && !(b.move && b.status === 'deleted'))
      .map((b) => ({
        change: changeOf(b),
        section: b.section ?? null,
        before: textBefore(b),
        after: b.newIndex !== null ? (after.blocks[b.newIndex]?.text ?? null) : null,
      })),
  };
}

/** Where a key output is, in the newer version if it still exists there. */
function cellOf(r: OutputImpact): string | null {
  const at = r.after ?? r.before;
  return at ? `${at.sheet}!${at.addr}` : null;
}

function outputImpactSection(impact: ImpactReport | null) {
  if (!impact) return null;
  return {
    comparison: `${impact.from} → ${impact.to}`,
    outputs: impact.rows.map((r) => ({
      output: r.label,
      cell: cellOf(r),
      before: r.before?.text ?? null,
      after: r.after?.text ?? null,
      change: r.deltaText,
      bps: r.bps,
    })),
    note: impact.note ?? null,
  };
}

/** Outputs whose move is larger than the workspace's impact rule allows. */
function ruleTriggers(w: WorkspaceRow, impact: ImpactReport | null): string[] {
  const limit = w.impact_bps;
  if (!limit || !impact) return [];
  return impact.rows
    .filter((r) => r.kind === 'percent' && r.bps !== null && Math.abs(r.bps) > limit)
    .map((r) => `${r.label} ${r.deltaText}`);
}

// The return type is the evidence format itself; it is inferred so the format is written once.
// oxlint-disable-next-line typescript/explicit-module-boundary-types -- see the line above
export async function buildEvidence(wf: Workflow, crId: number, viewer: string) {
  const { db } = wf;
  const cr = wf.cr(crId);
  const file = wf.file(cr.file_id);
  const workspace = wf.workspace(cr.workspace_id);
  const draft = wf.draft(cr.draft_id);
  const person = (userId: string | null | undefined): PersonRef | null => {
    if (!userId) return null;
    const u = wf.user(userId);
    return { id: u.id, name: u.name, title: u.title };
  };
  const versionRef = (versionId: number | null | undefined): VersionRef | null => {
    if (!versionId) return null;
    const v = wf.version(versionId);
    return {
      id: v.id,
      label: v.draft_id
        ? `Draft “${wf.draft(v.draft_id).name}” version ${v.number}`
        : `Main version ${v.number}`,
      number: v.number,
      sha256: v.blob,
      size: v.size,
    };
  };
  const base = wf.version(draft.base_version_id);
  const head = wf.version(draft.head_version_id);
  const merge = db.get<MergeRow>(
    'SELECT * FROM merges WHERE cr_id = ? AND ok = 1 ORDER BY id DESC LIMIT 1',
    crId,
  );
  const failedMerges = db.all<MergeRow>(
    'SELECT * FROM merges WHERE cr_id = ? AND ok = 0 ORDER BY id',
    crId,
  );

  // what changed: starting point -> final draft version
  const diff = await wf.compareVersions(base.id, head.id);
  let changes;
  if ('sheets' in diff) {
    changes = workbookChanges(diff);
  } else {
    const [before, after] = await Promise.all([
      wf.model('docx', base.blob),
      wf.model('docx', head.blob),
    ]);
    changes = documentChanges(diff, before, after);
  }

  const impact = await wf.crImpact(crId);
  const rule = cr.status === 'open' ? await wf.impactRule(crId) : null;
  const reviews = db
    .all<ReviewRow>('SELECT * FROM reviews WHERE cr_id = ? ORDER BY id', crId)
    .map((r) => ({
      reviewer: person(r.user_id),
      decision: r.state === 'approved' ? 'approved' : 'changes requested',
      at: r.created_at,
      comment: r.body || null,
      reviewedVersion: versionRef(r.version_id),
      sha256: r.version_sha,
      matchesFinalDraft: r.version_sha === head.blob,
      dismissed: !!r.dismissed,
      dismissedReason: r.dismissed_reason ?? null,
      dismissedAt: r.dismissed_at ?? null,
    }));
  const checks = db
    .all<CheckRunRow>('SELECT * FROM check_runs WHERE cr_id = ? ORDER BY id', crId)
    .map((c) => ({
      check: c.name,
      key: c.check_key,
      result: c.status,
      summary: c.summary,
      findings: c.details ? JSON.parse(c.details) : [],
      ranOn: versionRef(c.version_id),
      runner: c.runner,
      startedAt: c.started_at,
      completedAt: c.completed_at,
    }));
  const versions = db
    .all<VersionRow>('SELECT * FROM versions WHERE draft_id = ? ORDER BY number', draft.id)
    .map((v) => ({
      version: v.number,
      author: person(v.author_id),
      at: v.created_at,
      message: v.message,
      how: v.source === 'editor' ? 'edited in the browser' : 'uploaded',
      originalFileName: v.original_name ?? null,
      sha256: v.blob,
      size: v.size,
    }));
  const auditTrail = db
    .all<EventRow>('SELECT * FROM events WHERE cr_id = ? ORDER BY id', crId)
    .map((e) => ({
      at: e.created_at,
      by: person(e.actor_id),
      event: e.type,
      data: e.data ? JSON.parse(e.data) : {},
    }));
  const threads = db.all<CommentRow>(
    'SELECT * FROM comments WHERE cr_id = ? AND parent_id IS NULL',
    crId,
  );
  const decisions: MergeDecision[] = merge ? JSON.parse(merge.decisions ?? '[]') : [];

  return {
    format: EVIDENCE_FORMAT,
    generatedAt: new Date().toISOString(),
    generatedBy: person(viewer),
    generator: `${APP_NAME} proof of concept`,
    changeRequest: {
      number: cr.number,
      title: cr.title,
      reason: cr.description || null,
      status: cr.status,
      workspace: workspace.name,
      file: file.name,
      fileType: file.kind,
      author: person(cr.author_id),
      openedAt: cr.created_at,
      mergedAt: cr.merged_at ?? null,
      mergedBy: person(cr.merged_by),
      draft: draft.name,
    },
    fileHashes: {
      algorithm: 'SHA-256 of the exact file bytes',
      startingPoint: versionRef(base.id),
      finalDraftVersion: versionRef(head.id),
      mainBeforeMerge: merge ? versionRef(merge.main_version_id) : null,
      mergedMain: merge ? versionRef(merge.merged_version_id) : null,
    },
    whatChanged: changes,
    keyOutputImpact: outputImpactSection(impact),
    rules: {
      requiredApprovals: workspace.required_approvals,
      checksMustPass: !!workspace.require_checks,
      approvalsDismissedOnNewVersion: !!workspace.dismiss_stale_approvals,
      impactRule:
        workspace.impact_bps && workspace.impact_approver
          ? `A move of more than ${workspace.impact_bps} bps in a percentage key output needs approval from ${wf.user(workspace.impact_approver).name}`
          : null,
      impactRuleTriggeredBy: ruleTriggers(workspace, impact),
      impactRuleSatisfied: rule ? rule.satisfied : undefined,
    },
    versions,
    reviews,
    checks,
    conflicts: merge
      ? decisions.map((c) => ({
          location: c.sheet && c.sheet !== 'Document' ? `${c.sheet} · ${c.location}` : c.location,
          label: c.label ?? null,
          problem: c.description,
          startingPoint: c.base ?? null,
          main: c.main ?? null,
          draft: c.branch ?? null,
          decision: c.choice,
          decidedBy: person(c.decidedBy),
          decidedAt: merge.created_at,
        }))
      : [],
    merge: merge
      ? {
          at: merge.created_at,
          by: person(merge.merged_by),
          writer: WRITER_DESCRIPTIONS[merge.writer ?? ''] ?? WRITER_DESCRIPTIONS.rebuild,
          notices: JSON.parse(merge.notices ?? '[]'),
          selfCheck: JSON.parse(merge.self_check ?? 'null'),
          refusedAttempts: failedMerges.map((m) => {
            const check: Partial<SelfCheckResult> = JSON.parse(m.self_check ?? '{}');
            return { at: m.created_at, by: person(m.merged_by), residue: check.residue ?? [] };
          }),
        }
      : null,
    comments: { threads: threads.length, resolved: threads.filter((t) => t.resolved).length },
    auditTrail,
  };
}
