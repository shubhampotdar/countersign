/**
 * The engine's public surface for Node code (the server, the seed and test
 * scripts). Everything here is independent of the workflow: it reads, compares,
 * merges and writes workbooks and documents, and never touches the database.
 *
 * Browser code imports `./browser` instead, which exposes only types and pure
 * functions, so the web bundle does not pull in ExcelJS, JSZip or HyperFormula.
 */
import { bagSimilarity } from './common/align';
import { normText } from './docx/diff';
import { docxEngine } from './docx/engine';
import type { DocModel } from './docx/parse';
import type { AnyModel, FileEngine, FileKind } from './types';
import { xlsxEngine } from './xlsx/engine';
import type { WorkbookModel } from './xlsx/types';

export * from './types';
export type { DocumentItemChanges, ItemChange, ItemKind, WorkbookItemChanges } from './items';
export {
  DEFAULT_LIMITS,
  EngineLimitError,
  type LimitCode,
  type Limits,
  type ReadOptions,
} from './common/limits';
export {
  InvalidEditError,
  InvalidFileError,
  UnsafeOutputError,
  type InvalidFileCode,
} from './common/errors';
export { docxEngine } from './docx/engine';
export { xlsxEngine } from './xlsx/engine';

// workbooks
export { colToLetters, parseA1, toA1 } from './xlsx/a1';
export { cone, dependents, posKey, type Interaction } from './xlsx/deps';
export {
  buildDiffContext,
  diffWorkbooks,
  type AxisEntry,
  type DiffContext,
  type SheetDiff,
  type StructuralChange,
  type WorkbookDiff,
} from './xlsx/diff';
export type { CellChange } from './xlsx/classify';
export {
  FORMULA_WORK_BUDGET,
  formulaWork,
  TRACE_SKIPPED,
  traceNotice,
  tracesBeyondBudget,
  type FormulaWork,
} from './xlsx/formula';
export {
  markNotRecalculated,
  RECALC_FAILED,
  RECALC_SKIPPED,
  RECALC_TOO_MUCH_TEXT,
  recalcNotice,
} from './xlsx/recalc';
export type { ChangeRun } from './xlsx/runs';
export {
  mapOutputAnchors,
  outputImpact,
  type OutputAnchor,
  type OutputImpact,
} from './xlsx/outputs';
export { parseXlsx } from './xlsx/parse';
export {
  driversOf,
  driversOfDetailed,
  editsOf,
  outputsFed,
  outputsFedDetailed,
  TRACE_INCOMPLETE,
  traceOutputs,
  traceOutputsDetailed,
  type DriverRef,
  type DriversResult,
  type OutputsFed,
  type TracedOutputs,
} from './xlsx/trace';
export {
  cellKey,
  RECALC_ON_OPEN_NOTICE,
  type CellModel,
  type CellValue,
  type Pos,
  type SheetModel,
  type WorkbookModel,
} from './xlsx/types';
export {
  applyEdits,
  applyEditsDetailed,
  recalcXlsx,
  recalcXlsxDetailed,
  type CellEdit,
  type RecalculatedFile,
} from './xlsx/write';

// documents
export { diffDocs, type BlockDiff, type DocDiff, type Segment } from './docx/diff';
export { parseDocx, type DocBlock, type DocModel } from './docx/parse';
export { redlineDocx } from './docx/redline';
export { applyParagraphEdits, type ParagraphEdit } from './docx/write';

// packaging, signatures and checks
export { readStamp, stampPackage, type Stamp, type StampOptions, type StampReading } from './stamp';
export {
  canonicalJson,
  publicKeyId,
  signEvidence,
  verifyEvidence,
  type EvidenceSignature,
  type EvidenceVerdict,
  type SignedEvidence,
} from './evidence';
export type { CheckDefinition, CheckFinding, CheckInput, CheckOutcome } from './checks/types';

const engines: { [K in FileKind]: FileEngine<K> } = { xlsx: xlsxEngine, docx: docxEngine };

export function engineFor<K extends FileKind>(kind: K): FileEngine<K> {
  return engines[kind];
}

/** The kind of file a name refers to, from its extension; null when it is neither. */
export function kindFromName(name: string): FileKind | null {
  const ext = name.toLowerCase().split('.').pop();
  if (ext === 'xlsx' || ext === 'xlsm') return 'xlsx';
  if (ext === 'docx') return 'docx';
  return null;
}

/**
 * How alike two versions of a file are, from 0 to 1: the share of cells with
 * the same content at the same place, or of paragraphs with the same words.
 * Used to guess which version a copy without a version stamp came from.
 */
export function contentSimilarity(a: AnyModel, b: AnyModel): number {
  if ('sheets' in a && 'sheets' in b) return cellSimilarity(a, b);
  if ('blocks' in a && 'blocks' in b) return paragraphSimilarity(a, b);
  return 0;
}

/** Each cell's content (its formula, or its value as JSON) by sheet and position. */
function cellContents(model: WorkbookModel): Map<string, string> {
  const out = new Map<string, string>();
  for (const sheet of model.sheets) {
    for (const cell of Object.values(sheet.cells)) {
      const content = cell.formula ? `=${cell.formula}` : JSON.stringify(cell.value);
      out.set(`${sheet.name}|${cell.r}|${cell.c}`, content);
    }
  }
  return out;
}

function cellSimilarity(a: WorkbookModel, b: WorkbookModel): number {
  const before = cellContents(a);
  const after = cellContents(b);
  let same = 0;
  for (const [key, content] of before) if (after.get(key) === content) same++;
  const union = new Set([...before.keys(), ...after.keys()]).size;
  return union ? same / union : 1;
}

/** The text of each non-empty paragraph, whitespace collapsed. */
function paragraphTexts(model: DocModel): string[] {
  return model.blocks.map((block) => normText(block.text)).filter(Boolean);
}

function paragraphSimilarity(a: DocModel, b: DocModel): number {
  return bagSimilarity(paragraphTexts(a), paragraphTexts(b));
}
