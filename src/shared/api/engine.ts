/**
 * What the engine produces (parsed models, diffs, conflicts, key-output
 * readings) travels through the API in the engine's own types, from
 * src/engine/browser.ts. The contract checks only that each is an object:
 * the engine's tests own their shape, and walking a model of half a million
 * cells on every response would cost more than the request itself.
 *
 * Small values the API also reads from requests (a file kind, a cell
 * position, a comment's anchor) have full schemas.
 */
import { z } from 'zod';
import type * as engine from '../../engine/browser';

function engineObject<T>(): z.ZodCustom<T, T> {
  return z.custom<T>((value) => typeof value === 'object' && value !== null);
}

export const WorkbookModel = engineObject<engine.WorkbookModel>();
export type WorkbookModel = engine.WorkbookModel;
export const DocModel = engineObject<engine.DocModel>();
export type DocModel = engine.DocModel;
export const WorkbookDiff = engineObject<engine.WorkbookDiff>();
export type WorkbookDiff = engine.WorkbookDiff;
export const DocDiff = engineObject<engine.DocDiff>();
export type DocDiff = engine.DocDiff;
export const MergeConflict = engineObject<engine.MergeConflict>();
export type MergeConflict = engine.MergeConflict;
export const Interaction = engineObject<engine.Interaction>();
export type Interaction = engine.Interaction;
export const OutputImpact = engineObject<engine.OutputImpact>();
export type OutputImpact = engine.OutputImpact;
export const OutputReading = engineObject<engine.OutputReading>();
export type OutputReading = engine.OutputReading;
export const CheckFinding = engineObject<engine.CheckFinding>();
export type CheckFinding = engine.CheckFinding;

/** The verdict of re-reading a merged file; `note` says why no check was needed. */
export const SelfCheck = engineObject<engine.SelfCheckResult & { note?: string }>();
export type SelfCheck = z.infer<typeof SelfCheck>;

/** The counts of a diff by kind of change (cells edited, paragraphs inserted, ...). */
export const DiffCounts = z.record(z.string(), z.number());

export const FileKind = z.enum(['xlsx', 'docx']);
export type FileKind = z.infer<typeof FileKind>;

/** A cell: sheet name, 1-based row and column. */
export const Pos = z.object({ sheet: z.string(), r: z.number().int(), c: z.number().int() });
export type Pos = z.infer<typeof Pos>;

const RowOrColumn = z.number().int().min(0);

/** Where a comment points: a cell (sheet, r, c) or a paragraph (block, 0-based). */
export const Anchor = z.object({
  sheet: z.string().max(200).optional(),
  r: RowOrColumn.optional(),
  c: RowOrColumn.optional(),
  addr: z.string().max(20).optional(),
  block: RowOrColumn.optional(),
  /** a few words of what it pointed at, shown when it cannot be followed to a newer version */
  excerpt: z.string().max(500).optional(),
});
export type Anchor = z.infer<typeof Anchor>;
