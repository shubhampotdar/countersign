/**
 * Types shared by every file engine, and the contract the workflow layer
 * programs against. A `FileEngine<K>` turns the bytes of one kind of file into
 * a model, compares two models, merges three of them and writes the result
 * back; everything above it (drafts, change requests, review, merge) is the
 * same for workbooks and documents.
 */
import type { CheckDefinition } from './checks/types';
import type { ReadOptions } from './common/limits';
import type { DocDiff } from './docx/diff';
import type { DocModel } from './docx/parse';
import type { Interaction } from './xlsx/deps';
import type { WorkbookDiff } from './xlsx/diff';
import type { Pos, WorkbookModel } from './xlsx/types';

export type FileKind = 'xlsx' | 'docx';

/** The parsed model of each kind of file. */
export interface ModelByKind {
  xlsx: WorkbookModel;
  docx: DocModel;
}

/** What comparing two models of each kind returns. */
export interface DiffByKind {
  xlsx: WorkbookDiff;
  docx: DocDiff;
}

export type ModelOf<K extends FileKind> = ModelByKind[K];
export type DiffOf<K extends FileKind> = DiffByKind[K];
/** A model of either kind, for code that only passes models through. */
export type AnyModel = ModelOf<FileKind>;
export type AnyDiff = DiffOf<FileKind>;

/** A place a comment or a key output points at: a cell in a workbook, or a paragraph in a document. */
export interface Anchor {
  sheet?: string;
  r?: number;
  c?: number;
  addr?: string;
  /** paragraph index, 0-based (documents) */
  block?: number;
  /** short excerpt to display when the anchor cannot be followed to a newer version */
  excerpt?: string;
}

export interface ConflictVersion {
  exists: boolean;
  text: string;
  formula?: string;
  address?: string;
  detail?: string;
}

export interface ConflictOption {
  key: string;
  label: string;
  /**
   * The lines this option writes, in the order it writes them, each as the
   * conflict shows a line (a row's first values, a paragraph's text). Set on
   * every option of a replace conflict ('row-replace', 'col-replace',
   * 'paragraph-replace', 'row-replace-edit'), so each option can be shown as
   * exactly what it writes, whatever its key.
   */
  lines?: string[];
}

/** Something both sides of a merge changed differently, which a person has to decide. */
export interface MergeConflict {
  id: string;
  kind:
    | 'cell'
    | 'row-delete-edit'
    | 'col-delete-edit'
    | 'sheet-delete-edit'
    | 'sheet-rename'
    | 'sheet-add-add'
    | 'paragraph'
    | 'paragraph-delete-edit'
    /** both sides deleted the same rows, columns or paragraphs and put different ones in their place: one side's, never both */
    | 'row-replace'
    | 'col-replace'
    | 'paragraph-replace'
    /** one side replaced rows (deleted them and put its own in their place) the other side edited: the draft's, Main's, or both (Main's first) */
    | 'row-replace-edit'
    /**
     * one side's rows read two ways about equally (inputs pasted a row up, two names swapped) and the
     * other side edited one of them: 'follow' (the edit goes with its record) or 'stay' (it stays on
     * its row); each option's label says where the edit lands
     */
    | 'row-reading'
    /** a defined name, note, rule, sheet's visibility or the sheet order; a header, footer or note (`location` is the item's key) */
    | 'item';
  sheet: string;
  location: string;
  label?: string;
  description: string;
  base?: ConflictVersion;
  main?: ConflictVersion;
  branch?: ConflictVersion;
  options: ConflictOption[];
  allowCustom: boolean;
  /** the decision applied, when one was supplied */
  resolution?: string;
}

/** Conflict id -> 'main' | 'branch' | 'base' | 'keep' | 'delete' | 'custom:<typed input>'. */
export type Resolutions = Record<string, string>;

export interface WriteOutcome {
  buffer: Buffer;
  /** patch: Main's package edited in place; rebuild: regenerated with ExcelJS, which can lose parts */
  writer: 'patch' | 'rebuild';
  notices: string[];
  /** why the patch writer could not be used, when it was not */
  reason?: string;
  /** sheets whose rows were regenerated */
  restructured?: string[];
  /** package parts whose bytes changed */
  touched?: string[];
  /**
   * what the written file does not hold: parts a rebuild lost ("2 charts",
   * "1 pivot table"), and a draft's change to what the engine does not model
   * that the merge could not carry (a sentence naming it)
   */
  lost?: string[];
  /**
   * formulas written with the value they had, because the engine cannot
   * recalculate them ("S!B1", "'My Sheet'!C4"); the file read again does not
   * know them, so whoever stores it keeps this list
   */
  notRecalculated?: string[];
}

/** The verdict of re-reading a written merge and comparing it with both sides. */
export interface SelfCheckResult {
  ok: boolean;
  /** changes from each side found in the written file, and decisions applied */
  confirmed: { fromMain: number; fromDraft: number; decisions: number };
  /** every discrepancy; a non-empty list blocks the merge */
  residue: string[];
  /**
   * When the merged file would be one Excel repairs because a change the
   * engine cannot yet merge made it rebuild the file (columns inserted or
   * deleted, a sheet added, removed or moved): what the person can
   * do instead, as `cannotMergeYet` words it. Set only with a failed check;
   * the problems themselves stay in `residue`.
   */
  wayThrough?: string;
  /** formatting that differs although neither side changed it (reported, not blocking) */
  notes?: string[];
  /**
   * What a side changed that the merged file does not have, found by
   * comparing the merged file with both sides and the starting point
   * (round 11): formatting and parts beyond the cells, each named by
   * place. Not blocking: shown with the write's `lost`, which it adds to.
   */
  notCarried?: string[];
  /**
   * How many separate things were not carried, `notCarried` past its
   * ceiling naming only the first and naming one thing on several sheets in
   * one sentence (`boundedNotCarried`), so this less its length is not how
   * many more: set whenever `notCarried` is.
   */
  notCarriedCount?: number;
}

export interface EngineMergeResult<M> {
  /** the merged model (values recalculated for workbooks) */
  model: M;
  conflicts: MergeConflict[];
  unresolved: MergeConflict[];
  stats: Record<string, number>;
  write(
    sources: { base: Buffer; main: Buffer; branch: Buffer },
    options?: ReadOptions,
  ): Promise<WriteOutcome>;
  /** non-blocking: changes on one side that feed cells the other side changed (workbooks only) */
  interactions?: () => Interaction[];
  /**
   * Set when `interactions` does not look (it then returns []): one plain
   * sentence saying why, so a caller can tell "not traced" from "none found"
   */
  interactionsSkipped?: string;
  /** cells each side changed, in merged coordinates (workbooks only) */
  changedBy?: { main: Pos[]; branch: Pos[] };
  /** verify a written file by re-diffing it against both sides */
  selfCheck(written: M): SelfCheckResult;
  /**
   * Plain sentences about work the merge did not do, when there are any (for
   * workbooks: formulas not recalculated); `write` adds them to its notices
   */
  notices?: string[];
}

export interface FileEngine<K extends FileKind> {
  kind: K;
  label: string;
  mime: string;
  parse(buf: Buffer, options?: ReadOptions): Promise<ModelOf<K>>;
  diff(a: ModelOf<K>, b: ModelOf<K>, options?: ReadOptions): DiffOf<K>;
  /** `options.limits.mergeCells` bounds a merge of workbooks (the defaults when not given) */
  merge(
    base: ModelOf<K>,
    main: ModelOf<K>,
    branch: ModelOf<K>,
    resolutions: Resolutions,
    options?: ReadOptions,
  ): EngineMergeResult<ModelOf<K>>;
  checks: CheckDefinition<ModelOf<K>, DiffOf<K>>[];
  /** Follow an anchor from one version to a later one; null if what it pointed at was deleted. */
  mapAnchor(from: ModelOf<K>, to: ModelOf<K>, anchor: Anchor): Anchor | null;
}
