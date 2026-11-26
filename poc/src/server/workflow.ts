/**
 * The workflow layer: workspaces, files, drafts (branches), versions (commits),
 * change requests (pull requests), reviews, comments, checks and merging.
 * File-type specifics live behind FileEngine (src/engine).
 */
import { contentSimilarity, engineFor, kindFromName, type Anchor, type FileKind, type MergeConflict, type Resolutions } from '../engine';
import { readStamp, stampPackage, type Stamp } from '../engine/stamp';
import type { CellEdit } from '../engine/xlsx/write';
import { buildDiffContext, type DiffContext } from '../engine/xlsx/diff';
import { DOCX_KINDS, XLSX_KINDS, kindCounts, type KindKey } from '../shared/kinds';
import { applyEditsDetailed } from '../engine/xlsx/write';
import { colToLetters } from '../engine/xlsx/a1';
import { mapOutputAnchors, outputImpact as computeOutputImpact, type OutputImpact } from '../engine/xlsx/outputs';
import { cone, dependents, posKey } from '../engine/xlsx/deps';
import type { CheckRunner } from './checks/CheckRunner';
import type { Db, Row } from './db';
import type { StorageAdapter } from './storage/StorageAdapter';

export class HttpError extends Error {
  constructor(public status: number, message: string, public extra?: Record<string, unknown>) { super(message); }
}

const ZIP_MAGIC = Buffer.from([0x50, 0x4b, 0x03, 0x04]);
/** bump when diff results change, so cached summaries are recomputed */
const DIFF_ENGINE = 'diff-3';

export class Workflow {
  private models = new Map<string, Promise<unknown>>();
  private memo = new Map<string, unknown>();

  constructor(readonly db: Db, readonly storage: StorageAdapter, readonly runner: CheckRunner) {}

  // ------------------------------------------------------------------ caches

  async model(kind: FileKind, blob: string): Promise<any> {
    const key = `${kind}:${blob}`;
    let p = this.models.get(key);
    if (!p) {
      p = this.storage.get(blob).then((buf) => engineFor(kind).parse(buf));
      this.models.set(key, p);
      p.catch(() => this.models.delete(key));
      if (this.models.size > 200) this.models.delete(this.models.keys().next().value!);
    }
    return p;
  }

  /**
   * Alignment between two workbook models, cached by object identity. Safe
   * because models handed out by `model()` and merge results are never mutated.
   */
  private contexts = new WeakMap<object, WeakMap<object, DiffContext>>();
  readonly ctxFor = (a: any, b: any): DiffContext => {
    let inner = this.contexts.get(a);
    if (!inner) { inner = new WeakMap(); this.contexts.set(a, inner); }
    let ctx = inner.get(b);
    if (!ctx) { ctx = buildDiffContext(a, b); inner.set(b, ctx); }
    return ctx;
  };

  /**
   * Compute, in the background, what the change-request pages of open requests
   * need (models, diffs, merges, impact, interactions), so the first click on a
   * large workbook does not wait for it.
   */
  async warmUp() {
    const open = this.db.all("SELECT id FROM change_requests WHERE status = 'open' ORDER BY id DESC");
    for (const { id } of open) {
      try {
        const cr = this.cr(id), d = this.draft(cr.draft_id);
        await this.compareVersions(d.base_version_id, d.head_version_id);
        await this.allBlockers(id);
        await this.plannedWriter(id);
        if (this.file(cr.file_id).kind === 'xlsx') await this.interactions(id);
      } catch { /* a page will report the problem when opened */ }
      await new Promise((r) => setImmediate(r));
    }
  }

  private memoize<T>(key: string, fn: () => T): T {
    if (this.memo.has(key)) return this.memo.get(key) as T;
    const v = fn();
    this.memo.set(key, v);
    if (this.memo.size > 300) this.memo.delete(this.memo.keys().next().value!);
    return v;
  }

  // ------------------------------------------------------------------ helpers

  user(id: string) {
    const u = this.db.get('SELECT * FROM users WHERE id = ?', id);
    if (!u) throw new HttpError(400, `Unknown user ${id}`);
    return u;
  }
  workspace(id: number) {
    const w = this.db.get('SELECT * FROM workspaces WHERE id = ?', id);
    if (!w) throw new HttpError(404, 'Workspace not found');
    return w;
  }
  file(id: number) {
    const f = this.db.get('SELECT * FROM files WHERE id = ?', id);
    if (!f) throw new HttpError(404, 'File not found');
    return f;
  }
  draft(id: number) {
    const d = this.db.get('SELECT * FROM drafts WHERE id = ?', id);
    if (!d) throw new HttpError(404, 'Draft not found');
    return d;
  }
  version(id: number) {
    const v = this.db.get('SELECT * FROM versions WHERE id = ?', id);
    if (!v) throw new HttpError(404, 'Version not found');
    return v;
  }
  cr(id: number) {
    const c = this.db.get('SELECT * FROM change_requests WHERE id = ?', id);
    if (!c) throw new HttpError(404, 'Change request not found');
    return c;
  }

  event(type: string, actor: string | null, ids: { workspace?: number; file?: number; cr?: number }, data: Record<string, unknown> = {}) {
    this.db.run(
      'INSERT INTO events (workspace_id, file_id, cr_id, type, actor_id, data, created_at) VALUES (?,?,?,?,?,?,?)',
      ids.workspace ?? null, ids.file ?? null, ids.cr ?? null, type, actor, JSON.stringify(data), this.db.now(),
    );
  }

  private async validateUpload(kind: FileKind, buf: Buffer, name?: string) {
    if (name) {
      const k = kindFromName(name);
      if (!k) throw new HttpError(400, 'Only .xlsx workbooks and .docx documents are supported.');
      if (k !== kind) throw new HttpError(400, `This file is a ${kind === 'xlsx' ? 'workbook (.xlsx)' : 'document (.docx)'}; you uploaded a .${name.split('.').pop()} file.`);
    }
    if (buf.length < 4 || !buf.subarray(0, 4).equals(ZIP_MAGIC))
      throw new HttpError(400, 'This file is not a modern Office file (.xlsx/.docx). Password-protected files and old .xls/.doc files are not supported.');
    try {
      await engineFor(kind).parse(buf);
    } catch (e) {
      throw new HttpError(400, `Could not read this file: ${(e as Error).message}`);
    }
  }

  // ------------------------------------------------------------------ workspaces & files

  createWorkspace(name: string, description: string, opts: { requiredApprovals?: number; requireChecks?: boolean } = {}) {
    const { id } = this.db.run(
      'INSERT INTO workspaces (name, description, required_approvals, require_checks, created_at) VALUES (?,?,?,?,?)',
      name, description, opts.requiredApprovals ?? 1, opts.requireChecks === false ? 0 : 1, this.db.now(),
    );
    return this.workspace(id);
  }

  updateWorkspaceSettings(id: number, s: {
    requiredApprovals?: number; requireChecks?: boolean; dismissStale?: boolean;
    impactBps?: number | null; impactApprover?: string | null;
  }) {
    const w = this.workspace(id);
    if (s.impactApprover) this.user(s.impactApprover);
    const bps = s.impactBps === undefined ? w.impact_bps : s.impactBps === null || !(Number(s.impactBps) > 0) ? null : Math.round(Number(s.impactBps));
    this.db.run(
      'UPDATE workspaces SET required_approvals = ?, require_checks = ?, dismiss_stale_approvals = ?, impact_bps = ?, impact_approver = ? WHERE id = ?',
      Math.max(1, Math.min(4, s.requiredApprovals ?? w.required_approvals)),
      s.requireChecks === undefined ? w.require_checks : s.requireChecks ? 1 : 0,
      s.dismissStale === undefined ? w.dismiss_stale_approvals : s.dismissStale ? 1 : 0,
      bps, s.impactApprover === undefined ? w.impact_approver : s.impactApprover || null, id,
    );
    return this.workspace(id);
  }

  // ------------------------------------------------------------------ key outputs

  keyOutputs(fileId: number) {
    return this.db.all('SELECT * FROM key_outputs WHERE file_id = ? ORDER BY position, id', fileId);
  }

  async addKeyOutput(fileId: number, o: { sheet: string; r: number; c: number; label: string }, actor: string) {
    const f = this.file(fileId);
    if (f.kind !== 'xlsx') throw new HttpError(400, 'Key outputs apply to workbooks.');
    if (!o.label?.trim()) throw new HttpError(400, 'Give the output a label, e.g. “Levered IRR”.');
    const main = this.version(f.main_version_id);
    const m = await this.model('xlsx', main.blob);
    if (!m.sheets.some((s: any) => s.name === o.sheet)) throw new HttpError(400, `No sheet named ${o.sheet}`);
    const pos = this.db.get<{ n: number }>('SELECT COALESCE(MAX(position),0)+1 AS n FROM key_outputs WHERE file_id = ?', fileId)!.n;
    const { id } = this.db.run(
      'INSERT INTO key_outputs (file_id, label, sheet, r, c, version_id, position, created_by, created_at) VALUES (?,?,?,?,?,?,?,?,?)',
      fileId, o.label.trim(), o.sheet, o.r, o.c, main.id, pos, actor, this.db.now(),
    );
    this.event('file.key_output_added', actor, { workspace: f.workspace_id, file: fileId }, { label: o.label.trim(), sheet: o.sheet, addr: `${colToLetters(o.c)}${o.r}` });
    return this.db.get('SELECT * FROM key_outputs WHERE id = ?', id);
  }

  removeKeyOutput(id: number, actor: string) {
    const k = this.db.get('SELECT * FROM key_outputs WHERE id = ?', id);
    if (!k) throw new HttpError(404, 'Key output not found');
    this.db.run('DELETE FROM key_outputs WHERE id = ?', id);
    const f = this.file(k.file_id);
    this.event('file.key_output_removed', actor, { workspace: f.workspace_id, file: f.id }, { label: k.label });
  }

  /**
   * Impact on the key outputs of going from one workbook model to another.
   * Anchors are followed from the version they were recorded on, so they
   * survive inserted and deleted rows.
   */
  async outputImpact(fileId: number, before: any, after: any): Promise<OutputImpact[]> {
    const f = this.file(fileId);
    if (f.kind !== 'xlsx') return [];
    const outs = this.keyOutputs(fileId);
    if (!outs.length) return [];
    const byVersion = new Map<number, Row[]>();
    for (const o of outs) byVersion.set(o.version_id, [...(byVersion.get(o.version_id) ?? []), o]);
    const result = new Map<number, OutputImpact>();
    for (const [vid, group] of byVersion) {
      const anchorModel = await this.model('xlsx', this.version(vid).blob);
      const anchors = group.map((o) => ({ id: o.id, label: o.label, sheet: o.sheet, r: o.r, c: o.c }));
      for (const imp of computeOutputImpact(anchorModel, anchors, before, after, this.ctxFor)) result.set(imp.id, imp);
    }
    return outs.map((o) => result.get(o.id)!).filter(Boolean);
  }

  /** Values of the key outputs on one version (for the file page). */
  async outputValues(fileId: number, versionId: number) {
    const m = await this.model('xlsx', this.version(versionId).blob);
    return (await this.outputImpact(fileId, m, m)).map((i) => ({ id: i.id, label: i.label, kind: i.kind, reading: i.after }));
  }

  /** Follow every key output onto a new Main version (called after each merge). */
  async reanchorOutputs(fileId: number, newVersionId: number) {
    const outs = this.keyOutputs(fileId);
    if (!outs.length) return;
    const target = await this.model('xlsx', this.version(newVersionId).blob);
    for (const o of outs) {
      if (o.version_id === newVersionId) continue;
      const from = await this.model('xlsx', this.version(o.version_id).blob);
      const [a] = mapOutputAnchors(from, target, [{ id: o.id, label: o.label, sheet: o.sheet, r: o.r, c: o.c }], this.ctxFor);
      if (a) this.db.run('UPDATE key_outputs SET sheet = ?, r = ?, c = ?, version_id = ? WHERE id = ?', a.sheet, a.r, a.c, newVersionId, o.id);
    }
  }

  /**
   * What this change request does to the key outputs. When Main has not moved,
   * or the merge is clean, this is "Main now -> Main after merging". When there
   * are undecided conflicts it falls back to "starting point -> draft".
   */
  async crImpact(crId: number, resolutions?: Resolutions) {
    const cr = this.cr(crId);
    const f = this.file(cr.file_id);
    if (f.kind !== 'xlsx' || !this.keyOutputs(f.id).length) return null;
    if (cr.status === 'merged') {
      const mg = this.db.get('SELECT * FROM merges WHERE cr_id = ? AND ok = 1 ORDER BY id DESC LIMIT 1', crId);
      if (mg?.impact) return JSON.parse(mg.impact);
    }
    const m = await this.computeMerge(crId, resolutions ?? {});
    const baseM = await this.model('xlsx', m.base.blob), headM = await this.model('xlsx', m.head.blob);
    const decided = m.unresolved.length === 0;
    if (!m.mainMoved) {
      return { mode: 'merge', from: `Main v${m.main.number}`, to: 'after merging', rows: await this.outputImpact(f.id, baseM, headM), note: null };
    }
    const mainM = await this.model('xlsx', m.main.blob);
    if (decided) {
      return { mode: 'merge', from: `Main v${m.main.number}`, to: 'after merging', rows: await this.outputImpact(f.id, mainM, m.result!.model), note: null };
    }
    return {
      mode: 'draft', from: `Starting point (Main v${m.base.number})`, to: 'this draft',
      rows: await this.outputImpact(f.id, baseM, headM),
      note: `Main has changed since this draft started and ${m.unresolved.length} conflict${m.unresolved.length === 1 ? '' : 's'} still need a decision, so these are the draft's own changes; the resolution screen shows the outputs after merging.`,
    };
  }

  /** The workspace's impact rule applied to a change request. */
  async impactRule(crId: number, resolutions?: Resolutions) {
    const cr = this.cr(crId);
    const w = this.workspace(cr.workspace_id);
    if (!w.impact_bps || !w.impact_approver) return null;
    const approver = this.user(w.impact_approver);
    const impact = await this.crImpact(crId, resolutions);
    if (!impact) return { bps: w.impact_bps, approver: approver.id, approverName: approver.name, triggered: [], satisfied: true, applies: false };
    const rows: OutputImpact[] = [...impact.rows];
    if (impact.mode === 'draft') {
      // conflicts undecided: also look at the merge with Main's values kept, and take the larger move
      const m = await this.computeMerge(crId, resolutions ?? {});
      if (m.result) {
        const mainM = await this.model('xlsx', m.main.blob);
        rows.push(...await this.outputImpact(cr.file_id, mainM, m.result.model));
      }
    }
    const triggered = new Map<number, OutputImpact>();
    for (const r of rows) {
      if (r.kind !== 'percent' || r.bps === null || Math.abs(r.bps) <= w.impact_bps) continue;
      const prev = triggered.get(r.id);
      if (!prev || Math.abs(r.bps) > Math.abs(prev.bps!)) triggered.set(r.id, r);
    }
    const latest = this.reviewState(crId).get(approver.id);
    const satisfied = !!latest && latest.state === 'approved' && !latest.dismissed;
    return {
      bps: w.impact_bps, approver: approver.id, approverName: approver.name, approverTitle: approver.title, applies: true,
      triggered: [...triggered.values()].map((r) => ({ id: r.id, label: r.label, bps: r.bps, deltaText: r.deltaText })),
      satisfied,
    };
  }

  /** All reasons a change request cannot be merged yet, including the impact rule. */
  async allBlockers(crId: number, resolutions?: Resolutions) {
    const base = this.mergeBlockers(crId);
    const rule = this.cr(crId).status === 'open' ? await this.impactRule(crId, resolutions) : null;
    const blockers = [...base.blockers];
    if (rule && rule.triggered.length && !rule.satisfied) {
      const what = rule.triggered.map((t: any) => `${t.label} ${t.deltaText}`).join(', ');
      blockers.push(`${what} moves more than ${rule.bps} bps, so ${rule.approverName} (${rule.approverTitle}) must approve.`);
    }
    return { ...base, blockers, rule };
  }

  async addFile(workspaceId: number, name: string, buf: Buffer, actor: string, message = 'First version') {
    this.workspace(workspaceId);
    const kind = kindFromName(name);
    if (!kind) throw new HttpError(400, 'Only .xlsx workbooks and .docx documents are supported.');
    await this.validateUpload(kind, buf);
    if (this.db.get('SELECT id FROM files WHERE workspace_id = ? AND lower(name) = lower(?)', workspaceId, name))
      throw new HttpError(409, 'A file with this name already exists in the workspace.');
    const blob = await this.storage.put(buf);
    return this.db.tx(() => {
      const f = this.db.run('INSERT INTO files (workspace_id, name, kind, created_by, created_at) VALUES (?,?,?,?,?)',
        workspaceId, name, kind, actor, this.db.now());
      const v = this.db.run(
        `INSERT INTO versions (file_id, draft_id, number, blob, size, message, author_id, created_at, source, original_name)
         VALUES (?, NULL, 1, ?, ?, ?, ?, ?, 'initial', ?)`, f.id, blob, buf.length, message, actor, this.db.now(), name);
      this.db.run('UPDATE files SET main_version_id = ? WHERE id = ?', v.id, f.id);
      this.event('file.added', actor, { workspace: workspaceId, file: f.id }, { name, versionId: v.id });
      return this.file(f.id);
    });
  }

  // ------------------------------------------------------------------ drafts & versions

  startDraft(fileId: number, name: string, actor: string, baseVersionId?: number) {
    const f = this.file(fileId);
    const clean = name.trim() || 'Untitled draft';
    let base = f.main_version_id;
    if (baseVersionId !== undefined) {
      const v = this.version(baseVersionId);
      if (v.file_id !== fileId || v.draft_id) throw new HttpError(400, 'A draft can only start from a version of Main.');
      base = v.id;
    }
    const { id } = this.db.run(
      'INSERT INTO drafts (file_id, name, created_by, created_at, base_version_id, head_version_id) VALUES (?,?,?,?,?,?)',
      fileId, clean, actor, this.db.now(), base, base,
    );
    this.event('draft.started', actor, { workspace: f.workspace_id, file: fileId }, { draftId: id, name: clean });
    return this.draft(id);
  }

  async addDraftVersion(draftId: number, buf: Buffer, message: string, actor: string, source: 'upload' | 'editor', originalName?: string, write?: { writer: string; notices: string[] }) {
    const d = this.draft(draftId);
    if (d.status !== 'active') throw new HttpError(409, 'This draft has already been merged or closed.');
    const f = this.file(d.file_id);
    await this.validateUpload(f.kind, buf, originalName);
    const blob = await this.storage.put(buf);
    const head = this.version(d.head_version_id);
    if (head.blob === blob) throw new HttpError(409, 'This file is identical to the latest version of the draft.');
    const number = (this.db.get<{ n: number }>('SELECT COALESCE(MAX(number),0) AS n FROM versions WHERE draft_id = ?', draftId)!.n) + 1;
    const cr = this.db.get("SELECT * FROM change_requests WHERE draft_id = ? AND status = 'open'", draftId);
    const v = this.db.tx(() => {
      const v = this.db.run(
        `INSERT INTO versions (file_id, draft_id, number, blob, size, parent_id, message, author_id, created_at, source, original_name, write_mode, notices)
         VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)`,
        f.id, draftId, number, blob, buf.length, head.id, message.trim() || `Version ${number}`, actor, this.db.now(), source, originalName ?? null,
        write?.writer ?? 'upload', JSON.stringify(write?.notices ?? []),
      );
      this.db.run('UPDATE drafts SET head_version_id = ? WHERE id = ?', v.id, draftId);
      if (cr) {
        this.db.run('UPDATE change_requests SET updated_at = ? WHERE id = ?', this.db.now(), cr.id);
        this.event('cr.version_added', actor, { workspace: f.workspace_id, file: f.id, cr: cr.id }, { versionId: v.id, number, message, source });
        const w = this.workspace(f.workspace_id);
        if (w.dismiss_stale_approvals) {
          const approvals = this.db.all("SELECT * FROM reviews WHERE cr_id = ? AND state = 'approved' AND dismissed = 0", cr.id);
          if (approvals.length) {
            this.db.run("UPDATE reviews SET dismissed = 1, dismissed_reason = ?, dismissed_at = ? WHERE cr_id = ? AND state = 'approved' AND dismissed = 0",
              `Draft version ${number} was added after the approval`, this.db.now(), cr.id);
            this.event('cr.approvals_dismissed', null, { workspace: f.workspace_id, file: f.id, cr: cr.id }, {
              users: approvals.map((a) => a.user_id), reason: 'A new version was added after approval.',
            });
          }
        }
      }
      return this.version(v.id);
    });
    if (cr) await this.runChecks(cr.id);
    return v;
  }

  async editDraft(draftId: number, edits: CellEdit[], message: string, actor: string) {
    const d = this.draft(draftId);
    const f = this.file(d.file_id);
    if (f.kind !== 'xlsx') throw new HttpError(400, 'The in-browser editor currently supports workbooks only.');
    if (!edits.length) throw new HttpError(400, 'No edits to save.');
    const buf = await this.storage.get(this.version(d.head_version_id).blob);
    let out: Awaited<ReturnType<typeof applyEditsDetailed>>;
    try { out = await applyEditsDetailed(buf, edits); } catch (e) { throw new HttpError(400, (e as Error).message); }
    return this.addDraftVersion(draftId, out.buffer, message || `Edited ${edits.length} cell${edits.length === 1 ? '' : 's'} in the browser`, actor, 'editor', undefined, out);
  }

  async editDocDraft(draftId: number, blocks: { index: number; text: string }[], message: string, actor: string) {
    const d = this.draft(draftId);
    const f = this.file(d.file_id);
    if (f.kind !== 'docx') throw new HttpError(400, 'Not a document.');
    const buf = await this.storage.get(this.version(d.head_version_id).blob);
    const { applyParagraphEdits } = await import('../engine/docx/write');
    const out = await applyParagraphEdits(buf, blocks);
    return this.addDraftVersion(draftId, out, message || `Edited ${blocks.length} paragraph${blocks.length === 1 ? '' : 's'} in the browser`, actor, 'editor');
  }

  closeDraft(draftId: number, actor: string) {
    const d = this.draft(draftId);
    const cr = this.db.get("SELECT * FROM change_requests WHERE draft_id = ? AND status = 'open'", draftId);
    if (cr) throw new HttpError(409, 'Close the change request first.');
    this.db.run("UPDATE drafts SET status = 'closed' WHERE id = ?", draftId);
    const f = this.file(d.file_id);
    this.event('draft.closed', actor, { workspace: f.workspace_id, file: f.id }, { draftId, name: d.name });
  }

  // ------------------------------------------------------------------ stamps and returned copies

  versionLabel(v: Row) {
    if (v.draft_id) return `draft “${this.draft(v.draft_id).name}” version ${v.number}`;
    return `Main version ${v.number}${v.tag ? ` (${v.tag})` : ''}`;
  }

  /** The bytes handed out for a version, stamped with where they came from. */
  async stampedDownload(versionId: number, actor: string): Promise<Buffer> {
    const v = this.version(versionId);
    const f = this.file(v.file_id);
    const stamp: Stamp = {
      versionId: v.id, fileId: f.id, fileName: f.name, label: this.versionLabel(v), sha256: v.blob,
      downloadedAt: this.db.now(), downloadedBy: this.user(actor).name,
    };
    return stampPackage(await this.storage.get(v.blob), stamp);
  }

  /**
   * A copy came back (by email, from a shared drive...). Work out which version
   * it was based on: exactly, from its stamp, or as a stated guess from content.
   * The upload is kept by content hash so it can be opened as a draft next.
   */
  async placeCopy(fileId: number, buf: Buffer, originalName: string) {
    const f = this.file(fileId);
    await this.validateUpload(f.kind, buf, originalName);
    const token = await this.storage.put(buf);
    const upload = await engineFor(f.kind).parse(buf);
    const stamp = await readStamp(buf);
    let match: { how: 'stamp' | 'guess'; version: Row; similarity?: number; stamp?: Stamp; otherFile?: boolean } | null = null;
    if (stamp) {
      const v = this.db.get('SELECT * FROM versions WHERE id = ?', stamp.versionId);
      if (v && v.file_id === fileId && v.blob === stamp.sha256) match = { how: 'stamp', version: v, stamp };
      else if (v && v.file_id !== fileId) match = null;
    }
    if (!match) {
      let best: { v: Row; s: number } | null = null;
      const seen = new Set<string>();
      for (const v of this.db.all('SELECT * FROM versions WHERE file_id = ? ORDER BY draft_id IS NOT NULL, number DESC', fileId)) {
        if (seen.has(v.blob)) continue;
        seen.add(v.blob);
        const s = contentSimilarity(f.kind, await this.model(f.kind, v.blob), upload);
        if (!best || s > best.s + 1e-9) best = { v, s };
      }
      if (best) match = { how: 'guess', version: best.v, similarity: Math.round(best.s * 1000) / 1000 };
    }
    if (!match) throw new HttpError(400, 'This file has no versions to compare with.');
    const v = match.version;
    const diff: any = engineFor(f.kind).diff(await this.model(f.kind, v.blob), upload);
    const draft = v.draft_id ? this.draft(v.draft_id) : null;
    const suggestion = !draft ? 'new-draft' : draft.status === 'active' ? 'add-to-draft' : 'new-draft-from-base';
    const main = this.version(f.main_version_id);
    return {
      token, how: match.how, similarity: match.similarity ?? null,
      stamp: match.stamp ? { downloadedAt: match.stamp.downloadedAt, downloadedBy: match.stamp.downloadedBy ?? null } : null,
      foreignStamp: !!stamp && !match.stamp ? { fileName: stamp.fileName, label: stamp.label } : null,
      version: { id: v.id, number: v.number, draft_id: v.draft_id, tag: v.tag, locked: !!v.locked, created_at: v.created_at, label: this.versionLabel(v) },
      draft: draft ? { id: draft.id, name: draft.name, status: draft.status, base_version_id: draft.base_version_id } : null,
      isCurrentMain: v.id === main.id, mainNumber: main.number,
      summary: diff.summary, unchanged: diff.summary === 'No changes', suggestion, originalName,
    };
  }

  /** Turn a placed copy into a draft starting from the version it was based on. */
  async draftFromCopy(fileId: number, token: string, versionId: number, name: string, message: string, originalName: string, actor: string) {
    const f = this.file(fileId);
    if (!/^[a-f0-9]{64}$/.test(token) || !(await this.storage.has(token))) throw new HttpError(400, 'Upload the copy again.');
    const v = this.version(versionId);
    if (v.file_id !== fileId) throw new HttpError(400, 'That version belongs to another file.');
    const buf = await this.storage.get(token);
    let draftId: number;
    if (v.draft_id && this.draft(v.draft_id).status === 'active') {
      draftId = v.draft_id;
    } else {
      const base = v.draft_id ? this.draft(v.draft_id).base_version_id : v.id;
      draftId = this.startDraft(fileId, name || `Returned copy: ${originalName}`, actor, base).id;
    }
    const version = await this.addDraftVersion(draftId, buf, message || `Returned copy of ${this.versionLabel(v)}`, actor, 'upload', originalName);
    this.event('draft.from_copy', actor, { workspace: f.workspace_id, file: fileId }, {
      draftId, name: this.draft(draftId).name, matchText: this.versionLabel(v), versionId: v.id,
    });
    return { draft: this.draft(draftId), version };
  }

  // ------------------------------------------------------------------ change requests

  async openChangeRequest(draftId: number, title: string, description: string, reviewers: string[], actor: string) {
    const d = this.draft(draftId);
    if (d.status !== 'active') throw new HttpError(409, 'This draft is no longer active.');
    if (d.head_version_id === d.base_version_id) throw new HttpError(400, 'Add at least one version to the draft before asking for review.');
    if (this.db.get("SELECT id FROM change_requests WHERE draft_id = ? AND status = 'open'", draftId))
      throw new HttpError(409, 'This draft already has an open change request.');
    if (!title.trim()) throw new HttpError(400, 'Give the change request a title.');
    const f = this.file(d.file_id);
    const number = this.db.get<{ n: number }>('SELECT COALESCE(MAX(number),0)+1 AS n FROM change_requests WHERE workspace_id = ?', f.workspace_id)!.n;
    const id = this.db.tx(() => {
      const { id } = this.db.run(
        `INSERT INTO change_requests (number, workspace_id, file_id, draft_id, title, description, author_id, created_at, updated_at)
         VALUES (?,?,?,?,?,?,?,?,?)`, number, f.workspace_id, f.id, draftId, title.trim(), description.trim(), actor, this.db.now(), this.db.now());
      for (const r of new Set(reviewers)) if (r !== actor) { this.user(r); this.db.run('INSERT INTO cr_reviewers (cr_id, user_id) VALUES (?,?)', id, r); }
      this.event('cr.opened', actor, { workspace: f.workspace_id, file: f.id, cr: id }, { title: title.trim(), reviewers: [...new Set(reviewers)].filter((r) => r !== actor) });
      return id;
    });
    await this.runChecks(id);
    return this.cr(id);
  }

  setReviewers(crId: number, reviewers: string[], actor: string) {
    const cr = this.cr(crId);
    this.db.run('DELETE FROM cr_reviewers WHERE cr_id = ?', crId);
    for (const r of new Set(reviewers)) if (r !== cr.author_id) this.db.run('INSERT INTO cr_reviewers (cr_id, user_id) VALUES (?,?)', crId, r);
    this.event('cr.reviewers', actor, { workspace: cr.workspace_id, file: cr.file_id, cr: crId }, { reviewers });
  }

  async runChecks(crId: number) {
    const cr = this.cr(crId);
    const d = this.draft(cr.draft_id);
    const f = this.file(cr.file_id);
    const head = this.version(d.head_version_id), base = this.version(d.base_version_id);
    const engine = engineFor(f.kind);
    const started = this.db.now();
    const ids = engine.checks.map((c) =>
      this.db.run(
        `INSERT INTO check_runs (cr_id, version_id, check_key, name, status, runner, started_at) VALUES (?,?,?,?, 'running', ?, ?)`,
        crId, head.id, c.key, c.name, this.runner.name, started,
      ).id,
    );
    const results = await this.runner.run({ crId, versionId: head.id, kind: f.kind, baseBlob: base.blob, headBlob: head.blob });
    results.forEach((r, i) => {
      this.db.run('UPDATE check_runs SET status = ?, summary = ?, details = ?, completed_at = ? WHERE id = ?',
        r.outcome.status, r.outcome.summary, JSON.stringify(r.outcome.findings), this.db.now(), ids[i]);
    });
    const failed = results.filter((r) => r.outcome.status === 'failed').length;
    this.event('cr.checks', null, { workspace: f.workspace_id, file: f.id, cr: crId }, {
      versionId: head.id, passed: results.filter((r) => r.outcome.status === 'passed').length, failed, total: results.length,
    });
  }

  latestChecks(crId: number, versionId: number) {
    return this.db.all(
      `SELECT * FROM check_runs WHERE cr_id = ? AND version_id = ? AND id IN
        (SELECT MAX(id) FROM check_runs WHERE cr_id = ? AND version_id = ? GROUP BY check_key) ORDER BY id`,
      crId, versionId, crId, versionId,
    ).map((c) => ({ ...c, details: c.details ? JSON.parse(c.details) : [] }) as Row);
  }

  /** Latest non-dismissed review per user. */
  reviewState(crId: number) {
    const rows = this.db.all('SELECT * FROM reviews WHERE cr_id = ? ORDER BY id', crId);
    const latest = new Map<string, Row>();
    for (const r of rows) latest.set(r.user_id, r);
    return latest;
  }

  mergeBlockers(crId: number) {
    const cr = this.cr(crId);
    const w = this.workspace(cr.workspace_id);
    const d = this.draft(cr.draft_id);
    const blockers: string[] = [];
    if (cr.status !== 'open') blockers.push(cr.status === 'merged' ? 'Already merged.' : 'This change request is closed.');
    const latest = this.reviewState(crId);
    const approvals = [...latest.values()].filter((r) => r.state === 'approved' && !r.dismissed && r.user_id !== cr.author_id);
    if (approvals.length < w.required_approvals)
      blockers.push(`Needs ${w.required_approvals - approvals.length} more approval${w.required_approvals - approvals.length === 1 ? '' : 's'} (the author cannot approve their own request).`);
    const changesReq = [...latest.values()].filter((r) => r.state === 'changes_requested' && !r.dismissed);
    if (changesReq.length) blockers.push(`${changesReq.map((r) => this.user(r.user_id).name).join(', ')} requested changes.`);
    if (w.require_checks) {
      const checks = this.latestChecks(crId, d.head_version_id);
      if (!checks.length) blockers.push('Checks have not run yet.');
      if (checks.some((c) => c.status === 'running')) blockers.push('Checks are still running.');
      const failed = checks.filter((c) => c.status === 'failed');
      if (failed.length) blockers.push(`${failed.length} check${failed.length === 1 ? '' : 's'} failed: ${failed.map((c) => c.name).join(', ')}.`);
    }
    return { blockers, approvals: approvals.length, required: w.required_approvals };
  }

  async review(crId: number, state: 'approved' | 'changes_requested', body: string, actor: string) {
    const cr = this.cr(crId);
    if (cr.status !== 'open') throw new HttpError(409, 'This change request is not open.');
    if (cr.author_id === actor) throw new HttpError(403, 'You cannot approve or request changes on your own change request.');
    if (state === 'changes_requested' && !body.trim()) throw new HttpError(400, 'Say what needs to change.');
    const d = this.draft(cr.draft_id);
    // bind the review to the exact bytes that were reviewed
    const reviewed = this.version(d.head_version_id);
    this.db.run('INSERT INTO reviews (cr_id, user_id, state, body, version_id, version_sha, created_at) VALUES (?,?,?,?,?,?,?)',
      crId, actor, state, body.trim(), reviewed.id, reviewed.blob, this.db.now());
    if (!this.db.get('SELECT 1 FROM cr_reviewers WHERE cr_id = ? AND user_id = ?', crId, actor))
      this.db.run('INSERT INTO cr_reviewers (cr_id, user_id) VALUES (?,?)', crId, actor);
    this.db.run('UPDATE change_requests SET updated_at = ? WHERE id = ?', this.db.now(), crId);
    this.event(state === 'approved' ? 'cr.approved' : 'cr.changes_requested', actor,
      { workspace: cr.workspace_id, file: cr.file_id, cr: crId }, { body: body.trim(), versionId: d.head_version_id });
  }

  addComment(crId: number, body: string, anchor: Anchor | null, parentId: number | null, actor: string) {
    const cr = this.cr(crId);
    if (!body.trim()) throw new HttpError(400, 'Comment is empty.');
    const d = this.draft(cr.draft_id);
    let a = anchor;
    if (parentId) {
      const parent = this.db.get('SELECT * FROM comments WHERE id = ? AND cr_id = ?', parentId, crId);
      if (!parent) throw new HttpError(404, 'Thread not found');
      a = null;
      if (parent.resolved) this.db.run('UPDATE comments SET resolved = 0, resolved_by = NULL, resolved_at = NULL WHERE id = ?', parentId);
    }
    const { id } = this.db.run(
      'INSERT INTO comments (cr_id, parent_id, author_id, body, anchor, version_id, created_at) VALUES (?,?,?,?,?,?,?)',
      crId, parentId, actor, body.trim(), a ? JSON.stringify(a) : null, d.head_version_id, this.db.now(),
    );
    this.db.run('UPDATE change_requests SET updated_at = ? WHERE id = ?', this.db.now(), crId);
    this.event(parentId ? 'cr.reply' : 'cr.comment', actor, { workspace: cr.workspace_id, file: cr.file_id, cr: crId }, {
      commentId: id, parentId, excerpt: body.trim().slice(0, 140), anchor: a,
    });
    return this.db.get('SELECT * FROM comments WHERE id = ?', id)!;
  }

  resolveComment(commentId: number, resolved: boolean, actor: string) {
    const c = this.db.get('SELECT * FROM comments WHERE id = ?', commentId);
    if (!c) throw new HttpError(404, 'Comment not found');
    const root = c.parent_id ? this.db.get('SELECT * FROM comments WHERE id = ?', c.parent_id)! : c;
    this.db.run('UPDATE comments SET resolved = ?, resolved_by = ?, resolved_at = ? WHERE id = ?',
      resolved ? 1 : 0, resolved ? actor : null, resolved ? this.db.now() : null, root.id);
    const cr = this.cr(root.cr_id);
    this.event(resolved ? 'cr.thread_resolved' : 'cr.thread_reopened', actor, { workspace: cr.workspace_id, file: cr.file_id, cr: cr.id }, { commentId: root.id });
  }

  closeChangeRequest(crId: number, actor: string, reopen = false) {
    const cr = this.cr(crId);
    if (reopen) {
      if (cr.status !== 'closed') throw new HttpError(409, 'Only closed change requests can be reopened.');
      if (this.draft(cr.draft_id).status !== 'active') throw new HttpError(409, 'The draft is no longer active.');
      this.db.run("UPDATE change_requests SET status = 'open', updated_at = ? WHERE id = ?", this.db.now(), crId);
      this.event('cr.reopened', actor, { workspace: cr.workspace_id, file: cr.file_id, cr: crId });
      return;
    }
    if (cr.status !== 'open') throw new HttpError(409, 'This change request is not open.');
    this.db.run("UPDATE change_requests SET status = 'closed', updated_at = ? WHERE id = ?", this.db.now(), crId);
    this.event('cr.closed', actor, { workspace: cr.workspace_id, file: cr.file_id, cr: crId });
  }

  // ------------------------------------------------------------------ diff, anchors, merge

  async compareVersions(fromId: number, toId: number) {
    const a = this.version(fromId), b = this.version(toId);
    if (a.file_id !== b.file_id) throw new HttpError(400, 'Versions belong to different files.');
    const f = this.file(a.file_id);
    const [ma, mb] = await Promise.all([this.model(f.kind, a.blob), this.model(f.kind, b.blob)]);
    return this.memoize(`diff:${a.blob}:${b.blob}`, () => {
      const d = engineFor(f.kind).diff(ma, mb);
      this.db.run('INSERT OR IGNORE INTO diff_summaries (a_blob, b_blob, engine, counts, summary) VALUES (?,?,?,?,?)',
        a.blob, b.blob, DIFF_ENGINE, JSON.stringify(d.counts), d.summary);
      return d;
    });
  }

  /**
   * For each kind of change, the change request that shows it best (open ones
   * first, then the one most focused on that kind), so a first-time viewer can
   * go straight to "a formula change" or "a deleted column".
   */
  kindExamples() {
    const rows = this.db.all(`
      SELECT cr.id, cr.number, cr.title, cr.status, cr.workspace_id, f.kind, s.counts
      FROM change_requests cr JOIN drafts d ON d.id = cr.draft_id JOIN files f ON f.id = cr.file_id
      JOIN versions b ON b.id = d.base_version_id JOIN versions h ON h.id = d.head_version_id
      JOIN diff_summaries s ON s.a_blob = b.blob AND s.b_blob = h.blob AND s.engine = ?
      WHERE cr.status != 'closed'`, DIFF_ENGINE);
    const out: Array<{ kind: KindKey; crId: number; number: number; title: string; status: string; workspaceId: number; n: number }> = [];
    for (const def of [...XLSX_KINDS, ...DOCX_KINDS]) {
      let best: (typeof rows)[number] | null = null, bestScore = -1;
      for (const r of rows) {
        const n = kindCounts(r.kind, JSON.parse(r.counts));
        const mine = n[def.key] ?? 0;
        if (!mine) continue;
        const kinds = Object.entries(n).filter(([k, v]) => v && k !== 'recalc').length;
        // open beats merged; fewer other kinds beats more (a focused example); the "everything" request is the fallback
        const score = (r.status === 'open' ? 100 : 0) + (def.key === 'recalc' ? 0 : 50 / Math.max(1, kinds));
        if (score > bestScore) { best = r; bestScore = score; }
      }
      if (best) out.push({ kind: def.key, crId: best.id, number: best.number, title: best.title, status: best.status, workspaceId: best.workspace_id, n: kindCounts(best.kind, JSON.parse(best.counts))[def.key]! });
    }
    return out;
  }

  /** Counts and summary of what changed between two versions; read from the database when known. */
  async diffSummary(fromId: number, toId: number): Promise<{ kind: FileKind; counts: Record<string, number> | null; summary: string }> {
    const a = this.version(fromId), b = this.version(toId);
    const kind = this.file(a.file_id).kind as FileKind;
    if (a.blob === b.blob) return { kind, counts: null, summary: 'No changes yet' };
    const row = this.db.get('SELECT counts, summary FROM diff_summaries WHERE a_blob = ? AND b_blob = ? AND engine = ?', a.blob, b.blob, DIFF_ENGINE);
    if (row) return { kind, counts: JSON.parse(row.counts), summary: row.summary };
    const d = await this.compareVersions(fromId, toId);
    return { kind, counts: d.counts as Record<string, number>, summary: d.summary };
  }

  async mapAnchorToVersion(kind: FileKind, fromVersionId: number, toVersionId: number, anchor: Anchor): Promise<Anchor | null> {
    if (fromVersionId === toVersionId) return anchor;
    const a = this.version(fromVersionId), b = this.version(toVersionId);
    const [ma, mb] = await Promise.all([this.model(kind, a.blob), this.model(kind, b.blob)]);
    return this.memoize(`anchor:${a.blob}:${b.blob}:${JSON.stringify(anchor)}`, () => engineFor(kind).mapAnchor(ma, mb, anchor));
  }

  /** Three-way merge of the draft into main; dry run unless `commit`. */
  async computeMerge(crId: number, resolutions: Resolutions = {}) {
    const cr = this.cr(crId);
    const d = this.draft(cr.draft_id);
    const f = this.file(cr.file_id);
    const base = this.version(d.base_version_id), main = this.version(f.main_version_id), head = this.version(d.head_version_id);
    const mainMoved = main.id !== base.id;
    if (!mainMoved) return { mainMoved, base, main, head, conflicts: [] as MergeConflict[], unresolved: [] as MergeConflict[], stats: {}, result: null };
    const engine = engineFor(f.kind);
    const [mb, mm, mh] = await Promise.all([this.model(f.kind, base.blob), this.model(f.kind, main.blob), this.model(f.kind, head.blob)]);
    const key = `merge:${base.blob}:${main.blob}:${head.blob}:${JSON.stringify(resolutions)}`;
    const result = this.memoize(key, () => engine.merge(mb, mm, mh, resolutions));
    return { mainMoved, base, main, head, conflicts: result.conflicts, unresolved: result.unresolved, stats: result.stats, result };
  }

  /**
   * Non-blocking warning: changes that do not overlap but interact through
   * formulas (one side's change feeds a cell the other changed), and key
   * outputs that both sides' changes feed, so the merged number is one
   * neither side has seen.
   */
  async interactions(crId: number, resolutions: Resolutions = {}) {
    const m = await this.computeMerge(crId, resolutions);
    if (!m.mainMoved || !m.result?.interactions || !m.result.changedBy) return null;
    const cr = this.cr(crId);
    const key = `inter:${m.base.blob}:${m.main.blob}:${m.head.blob}:${JSON.stringify(resolutions)}`;
    return this.memoize(key, async () => {
      const pairs = m.result!.interactions!();
      const merged = m.result!.model;
      const deps = dependents(merged);
      const cb = m.result!.changedBy!;
      const coneMain = cone(deps, cb.main), coneBranch = cone(deps, cb.branch);
      const sharedOutputs: string[] = [];
      for (const o of this.keyOutputs(cr.file_id)) {
        const from = await this.model('xlsx', this.version(o.version_id).blob);
        const [a] = mapOutputAnchors(from, merged, [{ id: o.id, label: o.label, sheet: o.sheet, r: o.r, c: o.c }], this.ctxFor);
        if (!a) continue;
        const pk = posKey({ sheet: a.sheet, r: a.r, c: a.c });
        if (coneMain.has(pk) && coneBranch.has(pk)) sharedOutputs.push(o.label);
      }
      if (!pairs.length && !sharedOutputs.length) return null;
      return { pairs, sharedOutputs };
    });
  }

  /** Which writer a merge would use, and any warning to show before merging. */
  async plannedWriter(crId: number, resolutions: Resolutions = {}) {
    const m = await this.computeMerge(crId, resolutions);
    if (!m.mainMoved) return { writer: 'copy' as const, notices: [] as string[] };
    if (m.unresolved.length) return null;
    const out = await this.writeMerge(m);
    return { writer: out.writer, notices: out.notices, reason: out.reason };
  }

  private async writeMerge(m: Awaited<ReturnType<Workflow['computeMerge']>>) {
    const key = `write:${m.base.blob}:${m.main.blob}:${m.head.blob}:${JSON.stringify(m.conflicts.map((c) => [c.id, c.resolution]))}`;
    const cached = this.memo.get(key) as Awaited<ReturnType<NonNullable<typeof m.result>['write']>> | undefined;
    if (cached) return cached;
    const [b, mm, h] = await Promise.all([this.storage.get(m.base.blob), this.storage.get(m.main.blob), this.storage.get(m.head.blob)]);
    const out = await m.result!.write({ base: b, main: mm, branch: h });
    this.memo.set(key, out);
    return out;
  }

  async merge(crId: number, resolutions: Resolutions, actor: string) {
    const cr = this.cr(crId);
    const { blockers } = await this.allBlockers(crId, resolutions);
    if (blockers.length) throw new HttpError(409, blockers.join(' '), { blockers });
    const m = await this.computeMerge(crId, resolutions);
    if (m.unresolved.length) throw new HttpError(409, `${m.unresolved.length} conflict${m.unresolved.length === 1 ? '' : 's'} still need a decision.`, { conflicts: m.unresolved });
    const f = this.file(cr.file_id);
    const d = this.draft(cr.draft_id);
    const engine = engineFor(f.kind);
    let buf: Buffer;
    let writer: 'copy' | 'patch' | 'rebuild';
    let notices: string[] = [];
    let check: { ok: boolean; confirmed: { fromMain: number; fromDraft: number; decisions: number }; residue: string[]; note?: string };
    if (!m.mainMoved) {
      // nothing new on Main: the merged file is the reviewed draft version, byte for byte
      buf = await this.storage.get(m.head.blob);
      writer = 'copy';
      const diff: any = await this.compareVersions(m.base.id, m.head.id);
      const c = diff.counts;
      const n = f.kind === 'xlsx' ? c.input + c.formula + c.rowsInserted + c.rowsDeleted + c.colsInserted + c.colsDeleted + c.format : c.modified + c.inserted + c.deleted;
      check = {
        ok: true, confirmed: { fromMain: 0, fromDraft: n, decisions: 0 }, residue: [],
        note: 'Main had not changed since the draft started, so the merged file is the reviewed draft version byte for byte.',
      };
    } else {
      const out = await this.writeMerge(m);
      buf = out.buffer;
      writer = out.writer;
      notices = out.notices;
      const written = await engine.parse(buf); // check the actual bytes, not the in-memory result
      check = m.result!.selfCheck(written);
    }
    const blob = await this.storage.put(buf);
    const mainModel = await this.model(f.kind, m.main.blob);
    const mergedModel = await this.model(f.kind, blob);
    const impact = f.kind === 'xlsx' && this.keyOutputs(f.id).length
      ? { mode: 'merged', from: `Main v${m.main.number}`, to: 'after merging', rows: await this.outputImpact(f.id, mainModel, mergedModel), note: null }
      : null;
    const decisions = m.conflicts.map((c) => ({
      id: c.id, kind: c.kind, sheet: c.sheet, location: c.location, label: c.label, description: c.description,
      base: c.base?.text, main: c.main?.text, branch: c.branch?.text, choice: c.resolution, decidedBy: actor,
    }));
    const mergeRow = (ok: boolean, versionId: number | null) => this.db.run(
      `INSERT INTO merges (cr_id, base_version_id, main_version_id, draft_version_id, merged_version_id, merged_by, created_at, ok, decisions, self_check, writer, notices, impact)
       VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)`,
      crId, m.base.id, m.main.id, m.head.id, versionId, actor, this.db.now(), ok ? 1 : 0,
      JSON.stringify(decisions), JSON.stringify(check), writer, JSON.stringify(notices), impact ? JSON.stringify(impact) : null,
    );
    if (!check.ok) {
      mergeRow(false, null);
      this.event('cr.merge_check_failed', actor, { workspace: f.workspace_id, file: f.id, cr: crId }, { residue: check.residue.slice(0, 20), writer });
      throw new HttpError(409, `The merged file did not pass its self-check, so Main was not changed: ${check.residue[0]}`, { residue: check.residue });
    }
    const interactions = f.kind === 'xlsx' ? await this.interactions(crId, resolutions) : null;
    const number = this.db.get<{ n: number }>('SELECT COALESCE(MAX(number),0)+1 AS n FROM versions WHERE file_id = ? AND draft_id IS NULL', f.id)!.n;
    const vId = this.db.tx(() => {
      const v = this.db.run(
        `INSERT INTO versions (file_id, draft_id, number, blob, size, parent_id, merge_parent_id, message, author_id, created_at, change_request_id, source, write_mode, notices)
         VALUES (?, NULL, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'merge', ?, ?)`,
        f.id, number, blob, buf.length, m.main.id, m.head.id, `Merged change request #${cr.number}: ${cr.title}`, actor, this.db.now(), cr.id,
        writer, JSON.stringify(notices),
      );
      this.db.run('UPDATE files SET main_version_id = ? WHERE id = ?', v.id, f.id);
      this.db.run("UPDATE change_requests SET status = 'merged', merged_at = ?, merged_by = ?, merge_version_id = ?, updated_at = ? WHERE id = ?",
        this.db.now(), actor, v.id, this.db.now(), crId);
      this.db.run("UPDATE drafts SET status = 'merged' WHERE id = ?", d.id);
      mergeRow(true, v.id);
      this.event('cr.merge_verified', null, { workspace: f.workspace_id, file: f.id, cr: crId }, {
        confirmed: check.confirmed, writer, note: check.note ?? null, notices,
      });
      if (interactions) this.db.run('UPDATE merges SET interactions = ? WHERE cr_id = ? AND ok = 1 AND merged_version_id = ?', JSON.stringify(interactions), crId, v.id);
      this.event('cr.merged', actor, { workspace: f.workspace_id, file: f.id, cr: crId }, {
        versionId: v.id, number, mainMoved: m.mainMoved, conflictsResolved: m.conflicts.length, writer,
        resolutions: m.conflicts.map((c) => ({ id: c.id, sheet: c.sheet, location: c.location, label: c.label, choice: c.resolution })),
      });
      return v.id;
    });
    if (f.kind === 'xlsx') await this.reanchorOutputs(f.id, vId);
    return this.version(vId);
  }

  /**
   * Give a Main version a name and lock it ("IC version", "Sent to lender 12 Nov").
   * Versions are immutable anyway; a lock makes the name permanent and lists the
   * version as a reference point for "what changed since".
   */
  lockVersion(versionId: number, name: string, actor: string) {
    const v = this.version(versionId);
    if (v.draft_id) throw new HttpError(400, 'Only versions on Main can be locked.');
    if (v.locked) throw new HttpError(409, `Version ${v.number} is already locked as “${v.tag}”.`);
    const t = name.trim();
    if (!t) throw new HttpError(400, 'Give the locked version a name, e.g. “IC version”.');
    if (this.db.get('SELECT id FROM versions WHERE file_id = ? AND locked = 1 AND lower(tag) = lower(?)', v.file_id, t))
      throw new HttpError(409, `Another version of this file is already locked as “${t}”.`);
    this.db.run('UPDATE versions SET tag = ?, locked = 1, locked_by = ?, locked_at = ? WHERE id = ?', t, actor, this.db.now(), versionId);
    const f = this.file(v.file_id);
    this.event('version.locked', actor, { workspace: f.workspace_id, file: f.id }, { versionId, number: v.number, tag: t });
    return this.version(versionId);
  }

  /** "What changed since <locked version>": diff to current Main, output impact, and the change requests merged in between. */
  async changesSince(fileId: number, versionId: number) {
    const f = this.file(fileId);
    const from = this.version(versionId);
    if (from.file_id !== fileId || from.draft_id) throw new HttpError(400, 'Pick a version of Main of this file.');
    const to = this.version(f.main_version_id);
    const [mf, mt] = await Promise.all([this.model(f.kind, from.blob), this.model(f.kind, to.blob)]);
    const diff = await this.compareVersions(from.id, to.id);
    const rows = f.kind === 'xlsx' ? await this.outputImpact(f.id, mf, mt) : [];
    const crs = this.db.all(
      `SELECT v.number AS version_number, v.created_at AS merged_at, v.author_id AS merged_by, c.id, c.number, c.title, c.author_id
       FROM versions v JOIN change_requests c ON c.id = v.change_request_id
       WHERE v.file_id = ? AND v.draft_id IS NULL AND v.number > ? ORDER BY v.number`, fileId, from.number,
    );
    return {
      from, to, diff, before: mf, after: mt, crs,
      impact: rows.length ? { mode: 'since', from: from.tag ? `${from.tag} (v${from.number})` : `Main v${from.number}`, to: `Main now (v${to.number})`, rows, note: null } : null,
    };
  }

  tagVersion(versionId: number, tag: string, actor: string) {
    const v = this.version(versionId);
    if (v.draft_id) throw new HttpError(400, 'Only versions on Main can be marked as a release.');
    if (v.locked) throw new HttpError(409, `Version ${v.number} is locked as “${v.tag}”; its name cannot be changed.`);
    const t = tag.trim() || null;
    this.db.run('UPDATE versions SET tag = ? WHERE id = ?', t, versionId);
    const f = this.file(v.file_id);
    this.event(t ? 'version.tagged' : 'version.untagged', actor, { workspace: f.workspace_id, file: f.id }, { versionId, number: v.number, tag: t });
  }

  /** "Who last changed this cell / paragraph, and in which change request?" */
  async blame(fileId: number, anchor: Anchor) {
    const f = this.file(fileId);
    const versions = this.db.all('SELECT * FROM versions WHERE file_id = ? AND draft_id IS NULL ORDER BY number DESC', fileId);
    const engine = engineFor(f.kind);
    let cur: Anchor | null = anchor;
    for (let i = 0; i < versions.length - 1 && cur; i++) {
      const newer = versions[i], older = versions[i + 1];
      const [mo, mn] = await Promise.all([this.model(f.kind, older.blob), this.model(f.kind, newer.blob)]);
      const diff = this.memoize(`diff:${older.blob}:${newer.blob}`, () => engine.diff(mo, mn)) as any;
      if (changedAt(f.kind, diff, cur)) return this.blameResult(newer);
      cur = reverseAnchor(f.kind, diff, cur);
    }
    return cur ? this.blameResult(versions[versions.length - 1]) : null;
  }

  private blameResult(v: Row) {
    const cr = v.change_request_id ? this.cr(v.change_request_id) : null;
    const author = cr ? this.user(cr.author_id) : this.user(v.author_id);
    return { version: { id: v.id, number: v.number, created_at: v.created_at, message: v.message }, cr: cr && { id: cr.id, number: cr.number, title: cr.title }, author };
  }
}

function changedAt(kind: FileKind, diff: any, a: Anchor): boolean {
  if (kind === 'xlsx') {
    const s = diff.sheets.find((x: any) => x.newName === a.sheet);
    if (!s) return false;
    if (s.status === 'added') return true;
    if (s.rows.some((e: any) => e.new === a.r && e.status === 'inserted')) return true;
    if (s.cols.some((e: any) => e.new === a.c && e.status === 'inserted')) return true;
    return s.changes.some((c: any) => c.newR === a.r && c.newC === a.c && c.type !== 'recalc');
  }
  const blk = diff.blocks.find((b: any) => b.newIndex === a.block);
  return !!blk && blk.status !== 'same';
}

function reverseAnchor(kind: FileKind, diff: any, a: Anchor): Anchor | null {
  if (kind === 'xlsx') {
    const s = diff.sheets.find((x: any) => x.newName === a.sheet);
    if (!s || !s.oldName) return null;
    const r = s.rows.find((e: any) => e.new === a.r)?.old, c = s.cols.find((e: any) => e.new === a.c)?.old;
    if (!r || !c) return null;
    return { ...a, sheet: s.oldName, r, c };
  }
  const blk = diff.blocks.find((b: any) => b.newIndex === a.block);
  if (!blk || blk.oldIndex === null || blk.oldIndex === undefined) return null;
  return { ...a, block: blk.oldIndex };
}
