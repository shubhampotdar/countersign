/**
 * Evidence pack: the change-control record an auditor or model validator asks
 * for, for one change request. Everything in it is taken from stored records
 * (versions, reviews, checks, the merge record) and identified by SHA-256 of
 * the exact file bytes, so it can be checked against the files themselves.
 */
import { createHash, createPublicKey } from 'node:crypto';
import { canonicalJson } from '../engine/evidence';
import type { EvidenceListPage } from '../shared/api/evidence-digest';
import { modelRef } from './work/model-ref';
import { HttpError } from './errors';
import type { OutputImpact, SelfCheckResult } from '../engine';
import { publicKeyId, signEvidence } from '../engine/evidence';
import { APP_NAME } from '../shared/glossary';
import type { CheckFinding } from '../shared/api/engine';
import type { MergeTimeCheck } from '../shared/api/change-requests';
import { ENTRIES_SHOWN } from '../shared/api/bounds';
import type { EvidenceConflict, EvidencePack } from '../shared/api/evidence';
import { clipDeep, clipText, shownEventData } from './bounds';
import type { Impact } from '../shared/api/records';
import type { WorkspaceRow } from './db/tables/workspaces';
import type { Workflow } from './workflow';
import { selfCheckOf, storedNotCarried } from './not-carried';
import type { ReviewVerdict } from './workflow/approvals';
import type { MergeDecision } from './workflow/merge';
import { attempt, CHANGES_NOT_CHECKED, MERGE_NOT_CHECKED, valueOr } from './workflow/read-refusals';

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

/** Where a key output is, in the newer version if it still exists there. */
function cellOf(r: OutputImpact): string | null {
  const at = r.after ?? r.before;
  return at ? `${at.sheet}!${at.addr}` : null;
}

function outputImpactSection(impact: Impact | null): EvidencePack['keyOutputImpact'] {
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
function ruleTriggers(w: WorkspaceRow, impact: Impact | null): string[] {
  const limit = w.impactBps;
  if (!limit || !impact) return [];
  return impact.rows
    .filter((r) => r.kind === 'percent' && r.bps !== null && Math.abs(r.bps) > limit)
    .map((r) => `${r.label} ${r.deltaText}`);
}

/** Who someone is, as the pack names them. */
function personOf(wf: Workflow, userId: string | null | undefined): PersonRef | null {
  if (!userId) return null;
  const u = wf.user(userId);
  return { id: u.id, name: u.name, title: u.title };
}

/**
 * The conflicts a merged request's merge decided, whole, as the merge kept them: the pack shows
 * the first ENTRIES_SHOWN of them, clipped; `GET /change-requests/:id/conflicts/:conflictId` one.
 */
export function decidedConflicts(wf: Workflow, crId: number): EvidenceConflict[] {
  const merge = wf.db.merges.succeeded(crId);
  if (!merge) return [];
  // each person once, however many conflicts they decided
  const people = new Map<string, PersonRef | null>();
  const person = (userId: string | null | undefined) => {
    if (!userId) return null;
    if (!people.has(userId)) people.set(userId, personOf(wf, userId));
    return people.get(userId) ?? null;
  };
  return (JSON.parse(merge.decisions ?? '[]') as MergeDecision[]).map((c) =>
    decidedConflict(c, person(c.decidedBy), merge.createdAt),
  );
}

/**
 * One conflict a merged request's merge decided, whole, read by its id on its own: never the
 * whole list of decisions, which runs to megabytes. Undefined when that merge decided no such one.
 */
export function decidedConflictOf(
  wf: Workflow,
  crId: number,
  conflictId: string,
): EvidenceConflict | undefined {
  const kept = wf.db.merges.decision(crId, conflictId);
  if (!kept) return undefined;
  const c = JSON.parse(kept.decision) as MergeDecision;
  return decidedConflict(c, personOf(wf, c.decidedBy), kept.createdAt);
}

function decidedConflict(
  c: MergeDecision,
  decidedBy: PersonRef | null,
  decidedAt: string,
): EvidenceConflict {
  return {
    id: c.id,
    kind: c.kind,
    location: c.sheet && c.sheet !== 'Document' ? `${c.sheet} · ${c.location}` : c.location,
    label: c.label ?? null,
    problem: c.description,
    startingPoint: c.base ?? null,
    main: c.main ?? null,
    draft: c.branch ?? null,
    // a merge goes through only when every conflict has a decision
    decision: c.choice ?? '',
    decidedBy,
    decidedAt,
  };
}

/**
 * One list of an evidence pack, ENTRIES_SHOWN entries from `from`, how many it has, each entry's
 * hash and which of them are shown clipped (shared/api/evidence-digest.ts).
 */
export type EvidenceList = EvidenceListPage;

/**
 * A page of one list the evidence pack holds (a key of its `cut`, such as "conflicts"), worked
 * out as the pack is, so its entries are the pack's own, clipped the same way. 404 when this
 * request's pack has no such list.
 */
export async function evidenceList(
  wf: Workflow,
  crId: number,
  viewer: string,
  section: string,
  from: number,
): Promise<EvidenceList> {
  const wanted: Wanted = { section, from };
  await buildEvidence(wf, crId, viewer, wanted);
  if (!wanted.found)
    throw new HttpError('not_found', 'This evidence pack has no list by that name.');
  return { section, from, ...wanted.found };
}

/** An entry of a list as the pack shows it, its text clipped, and whether any was. */
function plain<T>(entry: T): { shown: T; clipped: boolean } {
  let clipped = false;
  const shown = clipDeep(entry, () => {
    clipped = true;
  });
  return { shown, clipped };
}

/** The same, for an entry that says when a value of its was cut (`clipped: true`). */
function flagged<T extends object>(entry: T): { shown: T; clipped: boolean } {
  const { shown, clipped } = plain(entry);
  return { shown: clipped ? { ...shown, clipped: true } : shown, clipped };
}

/**
 * An entry's hash, as `entryHash` (shared/api/evidence-digest.ts) gives it in the browser: the
 * SHA-256 of its canonical JSON, whole.
 */
function hashOf(entry: unknown): string {
  return createHash('sha256').update(canonicalJson(entry), 'utf8').digest('hex');
}

/** A list's digest, as `listDigest` gives it: the SHA-256 of its entries' hashes, one a line. */
function digestOf(hashes: readonly string[]): string {
  return createHash('sha256').update(hashes.join('\n'), 'utf8').digest('hex');
}

/** Which list a page is asked of, and, once the pack is worked out, that page. */
interface Wanted {
  section: string;
  from: number;
  found?: Pick<EvidenceListPage, 'count' | 'entries' | 'hashes' | 'clipped'>;
}

export async function buildEvidence(
  wf: Workflow,
  crId: number,
  viewer: string,
  /** a page of one list is asked for, rather than the pack */
  wanted?: Wanted,
): Promise<EvidencePack> {
  const { db } = wf;
  const cr = wf.cr(crId);
  const file = wf.file(cr.fileId);
  const workspace = wf.workspace(cr.workspaceId);
  const draft = wf.draft(cr.draftId);
  const person = (userId: string | null | undefined) => personOf(wf, userId);
  // what grows with the files or the conflicts: the first entries of each list, text clipped,
  // and how many each list has when it was cut
  const cut: Record<string, number> = {};
  // and, signed with the pack, a digest of each whole list it cut: the pack vouches for every entry
  const cutDigests: Record<string, string> = {};
  const listed = <T>(
    where: string,
    list: readonly T[],
    show: (entry: T) => { shown: T; clipped: boolean },
  ): T[] => {
    if (list.length > ENTRIES_SHOWN) {
      cut[where] = list.length;
      cutDigests[where] = digestOf(list.map(hashOf));
    }
    // the list a page is asked of: its entries from `from`, shown as the pack shows its first
    if (wanted?.section === where) {
      const part = list.slice(wanted.from, wanted.from + ENTRIES_SHOWN);
      const shownPart = part.map(show);
      wanted.found = {
        count: list.length,
        entries: shownPart.map((e) => e.shown),
        hashes: part.map(hashOf),
        clipped: shownPart.flatMap((e, i) => (e.clipped ? [i] : [])),
      };
    }
    return list.slice(0, ENTRIES_SHOWN).map((entry) => show(entry).shown);
  };
  const shown = <T>(where: string, list: readonly T[]): T[] => listed(where, list, plain);
  const shownSelfCheck = (check: SelfCheckResult | null) =>
    check && { ...check, residue: shown('merge.selfCheck.residue', check.residue) };
  // the same, for entries that say when a value of theirs was cut
  const shownFlagged = <T extends object>(where: string, list: readonly T[]): T[] =>
    listed(where, list, flagged);
  const versionRef = (versionId: number | null | undefined): VersionRef | null => {
    if (!versionId) return null;
    const v = wf.version(versionId);
    return {
      id: v.id,
      label: v.draftId
        ? `Draft “${wf.draft(v.draftId).name}” version ${v.number}`
        : `Main version ${v.number}`,
      number: v.number,
      sha256: v.blob,
      size: v.size,
    };
  };
  const base = wf.version(draft.baseVersionId);
  const head = wf.version(draft.headVersionId);
  const merge = db.merges.succeeded(crId);
  const failedMerges = db.merges.refused(crId);

  // what changed: starting point -> final draft version
  // a read never fails because an act would be refused: what the engine cannot do is said
  const compared = await attempt(wf.log, 'Comparing for the evidence', CHANGES_NOT_CHECKED, () =>
    wf.results.of('evidenceChanges', {
      kind: file.kind,
      base: modelRef(base),
      head: modelRef(head),
    }),
  );
  // what was reviewed is no more than this pack says: a comparison not made says why
  const changes = compared.ok
    ? compared.value
    : {
        summary: compared.refusal.message,
        items: [],
        notices: [compared.refusal.message],
        notRecalculated: [],
      };

  const planned =
    cr.status === 'merged'
      ? null
      : await attempt(wf.log, 'Working out the merge', MERGE_NOT_CHECKED, () =>
          wf.computeMerge(crId),
        );
  const refused = planned && !planned.ok ? planned.refusal : undefined;
  const impact = valueOr(
    await attempt(wf.log, 'Working out the impact', MERGE_NOT_CHECKED, () =>
      wf.crImpact(crId, {}, refused),
    ),
    null,
  );
  const rule =
    cr.status === 'open'
      ? valueOr(
          await attempt(wf.log, 'Judging the impact rule', MERGE_NOT_CHECKED, () =>
            wf.impactRule(crId, {}, refused),
          ),
          null,
        )
      : null;
  // which approvals counted: as kept with the merge, or, before one, as they stand now
  const verdicts = new Map(
    (merge
      ? merge.approvals
        ? (JSON.parse(merge.approvals) as ReviewVerdict[])
        : []
      : wf.reviewVerdicts(crId)
    ).map((v) => [v.reviewId, v]),
  );
  const reviews = db.reviews.ofChangeRequest(crId).map((r) => ({
    reviewer: person(r.userId),
    decision: r.state === 'approved' ? 'approved' : 'changes requested',
    at: r.createdAt,
    comment: r.body || null,
    reviewedVersion: versionRef(r.versionId),
    sha256: r.versionSha,
    matchesFinalDraft: r.versionSha === head.blob,
    dismissed: r.dismissed,
    dismissedReason: r.dismissedReason ?? null,
    dismissedAt: r.dismissedAt ?? null,
    countedAtMerge: verdicts.get(r.id)?.counts ?? null,
    notCountedReason: verdicts.get(r.id)?.reason ?? null,
  }));
  const checks = db.checkRuns.ofChangeRequest(crId).map((c, i) => ({
    check: c.name,
    key: c.checkKey,
    result: c.status,
    summary: c.summary,
    findings: shown<CheckFinding>(`checks[${i}].findings`, c.details ? JSON.parse(c.details) : []),
    ranOn: versionRef(c.versionId),
    runner: c.runner,
    startedAt: c.startedAt,
    completedAt: c.completedAt,
  }));
  const versions = db.versions.ofDraft(draft.id, 'oldest first').map((v) => ({
    version: v.number,
    author: person(v.authorId),
    at: v.createdAt,
    message: v.message,
    how: v.source === 'editor' ? 'edited in the browser' : 'uploaded',
    originalFileName: v.originalName ?? null,
    sha256: v.blob,
    size: v.size,
  }));
  const auditTrail = db.events.ofChangeRequest(crId).map((e) => ({
    at: e.createdAt,
    by: person(e.actorId),
    event: e.type,
    data: shownEventData(e.data),
  }));
  const threads = db.comments.threadCounts(crId);

  const pack: Omit<EvidencePack, 'signature'> = {
    format: EVIDENCE_FORMAT,
    generatedAt: new Date().toISOString(),
    generatedBy: person(viewer),
    generator: APP_NAME,
    changeRequest: {
      number: cr.number,
      title: cr.title,
      reason: cr.description || null,
      status: cr.status,
      workspace: workspace.name,
      workspaceId: workspace.id,
      file: file.name,
      fileId: file.id,
      fileType: file.kind,
      author: person(cr.authorId),
      openedAt: cr.createdAt,
      mergedAt: cr.mergedAt ?? null,
      mergedBy: person(cr.mergedBy),
      draft: draft.name,
    },
    fileHashes: {
      algorithm: 'SHA-256 of the exact file bytes',
      startingPoint: versionRef(base.id),
      finalDraftVersion: versionRef(head.id),
      mainBeforeMerge: merge ? versionRef(merge.mainVersionId) : null,
      mergedMain: merge ? versionRef(merge.mergedVersionId) : null,
    },
    whatChanged: {
      ...changes,
      summary: clipText(changes.summary),
      ...(changes.cells ? { cells: shownFlagged('whatChanged.cells', changes.cells) } : {}),
      ...(changes.structural
        ? { structural: shown('whatChanged.structural', changes.structural) }
        : {}),
      ...(changes.paragraphs
        ? { paragraphs: shownFlagged('whatChanged.paragraphs', changes.paragraphs) }
        : {}),
      items: shownFlagged('whatChanged.items', changes.items),
      ...(changes.alsoDifferent
        ? { alsoDifferent: shown('whatChanged.alsoDifferent', changes.alsoDifferent) }
        : {}),
      // and what writing the final draft could not recalculate, which a diff of stored files cannot see
      notices: shown('whatChanged.notices', [
        ...new Set([...changes.notices, ...JSON.parse(head.notices ?? '[]')]),
      ]),
      notRecalculated: shown('whatChanged.notRecalculated', [
        ...new Set([...changes.notRecalculated, ...JSON.parse(head.notRecalculated ?? '[]')]),
      ]),
    },
    keyOutputImpact: outputImpactSection(impact),
    rules: {
      requiredApprovals: workspace.requiredApprovals,
      checksMustPass: workspace.requireChecks,
      approvalsDismissedOnNewVersion: workspace.dismissStaleApprovals,
      impactRule:
        workspace.impactBps && workspace.impactApprover
          ? `A move of more than ${workspace.impactBps} bps in a percentage key output needs approval from ${wf.user(workspace.impactApprover).name}`
          : null,
      impactRuleTriggeredBy: ruleTriggers(workspace, impact),
      impactRuleSatisfied: rule ? rule.satisfied : undefined,
    },
    versions,
    reviews,
    checks,
    conflicts: shownFlagged('conflicts', decidedConflicts(wf, crId)),
    merge: merge
      ? {
          at: merge.createdAt,
          by: person(merge.mergedBy),
          // a merge recorded without its writer is not assumed to have been rebuilt
          writer: WRITER_DESCRIPTIONS[merge.writer ?? ''] ?? 'not recorded',
          notices: shown('merge.notices', JSON.parse(merge.notices ?? '[]')),
          lost: shown('merge.lost', JSON.parse(merge.lost ?? '[]')),
          notRecalculated: shown(
            'merge.notRecalculated',
            JSON.parse(merge.notRecalculated ?? '[]'),
          ),
          // absent from a merge recorded before it was kept: not known, never none
          ...storedNotCarried(merge.notCarried),
          checksAtMerge: (JSON.parse(merge.mergeChecks ?? '[]') as MergeTimeCheck[]).map((c) => ({
            check: c.name,
            key: c.key,
            result: c.status,
            summary: c.summary,
          })),
          selfCheck: shownSelfCheck(selfCheckOf(merge.selfCheck)),
          refusedAttempts: failedMerges.map((m, i) => {
            const check: Partial<SelfCheckResult> = JSON.parse(m.selfCheck ?? '{}');
            return {
              at: m.createdAt,
              by: person(m.mergedBy),
              residue: shown(`merge.refusedAttempts[${i}].residue`, check.residue ?? []),
              ...(check.wayThrough ? { wayThrough: check.wayThrough } : {}),
            };
          }),
        }
      : null,
    comments: threads,
    auditTrail,
    ...(Object.keys(cut).length ? { cut, cutDigests } : {}),
  };
  // signed with the instance's key, so the pack can be checked offline (D17)
  return signEvidence(pack, db.instanceKeys.get('evidence-ed25519'));
}

/** The public half of the key that signs this instance's evidence packs. */
export function evidenceKey(db: Workflow['db']): { keyId: string; publicKey: string } {
  const publicKey = createPublicKey(db.instanceKeys.get('evidence-ed25519'))
    .export({ type: 'spki', format: 'pem' })
    .toString();
  return { keyId: publicKeyId(publicKey), publicKey };
}
