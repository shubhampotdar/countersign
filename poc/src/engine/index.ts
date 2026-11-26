/**
 * One interface per file type, so the workflow layer (drafts, change requests,
 * review, merge) does not care whether it is handling a workbook or a document.
 */
import type { CheckDefinition, FileKind } from './checks/types';
import { xlsxChecks } from './checks/xlsx-checks';
import { parseXlsx } from './xlsx/parse';
import { buildDiffContext, diffWorkbooks, type WorkbookDiff } from './xlsx/diff';
import { mergeWorkbooks, type MergeConflict, type Resolutions } from './xlsx/merge';
import { writeXlsxTiered } from './xlsx/write';
import { selfCheckXlsx } from './xlsx/selfcheck';
import { findInteractions, type Interaction, type Pos } from './xlsx/deps';
export type { Interaction, Pos };
import type { WorkbookModel } from './xlsx/types';
import { toA1 } from './xlsx/a1';
import { bagSimilarity } from './common/align';

export type { FileKind, MergeConflict, Resolutions };

export interface Anchor {
  /** xlsx */
  sheet?: string; r?: number; c?: number; addr?: string;
  /** docx: block (paragraph) index, 0-based */
  block?: number;
  /** short excerpt to display when the anchor cannot be mapped */
  excerpt?: string;
}

export interface EngineMergeResult {
  /** merged model (values recalculated for workbooks) */
  model: any;
  conflicts: MergeConflict[];
  unresolved: MergeConflict[];
  stats: Record<string, number>;
  write(sources: { base: Buffer; main: Buffer; branch: Buffer }): Promise<WriteOutcome>;
  /** non-blocking: changes on one side that feed cells the other side changed (workbooks only) */
  interactions?: () => Interaction[];
  /** cells each side changed, in merged coordinates (workbooks only) */
  changedBy?: { main: Pos[]; branch: Pos[] };
  /** verify a written file: re-diff it against both sides (see selfcheck.ts) */
  selfCheck(written: any): SelfCheckResult;
}

export interface WriteOutcome {
  buffer: Buffer;
  writer: 'patch' | 'rebuild';
  notices: string[];
  reason?: string;
}

export interface SelfCheckResult {
  ok: boolean;
  /** changes from each side confirmed present in the merged file */
  confirmed: { fromMain: number; fromDraft: number; decisions: number };
  /** every discrepancy found; empty when ok */
  residue: string[];
}

export interface FileEngine<M = any, D extends { summary: string } = any> {
  kind: FileKind;
  label: string;
  mime: string;
  parse(buf: Buffer): Promise<M>;
  diff(a: M, b: M): D;
  merge(base: M, main: M, branch: M, resolutions: Resolutions): EngineMergeResult;
  checks: CheckDefinition<M, D>[];
  /** Follow an anchor from one version to a later one; null if it was deleted. */
  mapAnchor(from: M, to: M, anchor: Anchor): Anchor | null;
}

export const xlsxEngine: FileEngine<WorkbookModel, WorkbookDiff> = {
  kind: 'xlsx',
  label: 'Excel workbook',
  mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  parse: parseXlsx,
  diff: (a, b) => diffWorkbooks(a, b),
  merge(base, main, branch, resolutions) {
    const r = mergeWorkbooks(base, main, branch, resolutions);
    return {
      model: r.model,
      conflicts: r.conflicts,
      unresolved: r.unresolved,
      stats: r.stats,
      write: (src) => writeXlsxTiered(r.model, r.plan, src, main),
      selfCheck: (written) => selfCheckXlsx(base, main, branch, written, r.conflicts),
      interactions: () => findInteractions(r.model, r.changedBy),
      changedBy: r.changedBy,
    };
  },
  checks: xlsxChecks,
  mapAnchor(from, to, anchor) {
    if (!anchor.sheet || !anchor.r || !anchor.c) return anchor;
    const ctx = buildDiffContext(from, to);
    const tr = ctx.transforms.get(anchor.sheet.toLowerCase());
    if (!tr || !tr.newName) return null;
    const r = tr.rows.get(anchor.r), c = tr.cols.get(anchor.c);
    if (!r || !c) return null;
    return { ...anchor, sheet: tr.newName, r, c, addr: toA1(r, c) };
  },
};

const engines: Partial<Record<FileKind, FileEngine>> = { xlsx: xlsxEngine };

/** How alike two versions are (0..1), used to place an unstamped copy. */
export function contentSimilarity(kind: FileKind, a: any, b: any): number {
  if (kind === 'xlsx') {
    const keys = (m: WorkbookModel) => {
      const out = new Map<string, string>();
      for (const s of m.sheets) for (const c of Object.values(s.cells)) out.set(`${s.name}|${c.r}|${c.c}`, c.formula ? `=${c.formula}` : JSON.stringify(c.value));
      return out;
    };
    const ka = keys(a), kb = keys(b);
    let same = 0;
    for (const [k, v] of ka) if (kb.get(k) === v) same++;
    const union = new Set([...ka.keys(), ...kb.keys()]).size;
    return union ? same / union : 1;
  }
  const words = (m: any) => m.blocks.map((x: any) => x.text.replace(/\s+/g, ' ').trim()).filter(Boolean);
  return bagSimilarity(words(a), words(b));
}

export function registerEngine(e: FileEngine) {
  engines[e.kind] = e;
}

export function engineFor(kind: FileKind): FileEngine {
  const e = engines[kind];
  if (!e) throw new Error(`No engine for ${kind}`);
  return e;
}

export function kindFromName(name: string): FileKind | null {
  const ext = name.toLowerCase().split('.').pop();
  return ext === 'xlsx' || ext === 'xlsm' ? 'xlsx' : ext === 'docx' ? 'docx' : null;
}
