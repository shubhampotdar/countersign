/**
 * The kinds of change a reviewer can meet, in one place: how each is named,
 * counted and coloured. Used by change-request lists and headers, the diff
 * legend and filters, and the "where to see each kind" index.
 */

export type KindKey =
  | 'formula'
  | 'hardcoded'
  | 'input'
  | 'format'
  | 'recalc'
  | 'rowsInserted'
  | 'rowsDeleted'
  | 'colsInserted'
  | 'colsDeleted'
  | 'sheetsAdded'
  | 'sheetsRemoved'
  | 'sheetsRenamed'
  | 'paraModified'
  | 'paraInserted'
  | 'paraDeleted'
  | 'paraMoved'
  | 'items';

export interface KindDef {
  key: KindKey;
  /** singular and plural noun phrase, e.g. "formula changed" / "formulas changed" */
  one: string;
  many: string;
  /** colour family used by chips, swatches and grid tints */
  tone: 'input' | 'formula' | 'bad' | 'format' | 'recalc' | 'ins' | 'del' | 'sheet' | 'move';
  /** short explanation for legends and tooltips */
  help: string;
}

export const XLSX_KINDS: KindDef[] = [
  {
    key: 'formula',
    one: 'formula changed',
    many: 'formulas changed',
    tone: 'formula',
    help: 'The calculation itself was edited.',
  },
  {
    key: 'hardcoded',
    one: 'formula typed over',
    many: 'formulas typed over',
    tone: 'bad',
    help: 'A formula was replaced by a typed number, so it no longer follows its inputs.',
  },
  {
    key: 'input',
    one: 'input changed',
    many: 'inputs changed',
    tone: 'input',
    help: 'Someone typed a different number or text.',
  },
  {
    key: 'format',
    one: 'formatting change',
    many: 'formatting changes',
    tone: 'format',
    help: 'Only the number format, font or fill changed.',
  },
  {
    key: 'rowsInserted',
    one: 'row inserted',
    many: 'rows inserted',
    tone: 'ins',
    help: 'A whole row was added. References around it shift; that is not counted as a change.',
  },
  {
    key: 'rowsDeleted',
    one: 'row deleted',
    many: 'rows deleted',
    tone: 'del',
    help: 'A whole row was removed.',
  },
  {
    key: 'colsInserted',
    one: 'column inserted',
    many: 'columns inserted',
    tone: 'ins',
    help: 'A whole column was added.',
  },
  {
    key: 'colsDeleted',
    one: 'column deleted',
    many: 'columns deleted',
    tone: 'del',
    help: 'A whole column was removed.',
  },
  {
    key: 'sheetsAdded',
    one: 'sheet added',
    many: 'sheets added',
    tone: 'sheet',
    help: 'A new sheet.',
  },
  {
    key: 'sheetsRemoved',
    one: 'sheet removed',
    many: 'sheets removed',
    tone: 'del',
    help: 'A sheet was deleted.',
  },
  {
    key: 'sheetsRenamed',
    one: 'sheet renamed',
    many: 'sheets renamed',
    tone: 'sheet',
    help: 'Same sheet, new name. Formulas that point at it are renamed too; that is not counted as a change.',
  },
  {
    key: 'recalc',
    one: 'recalculated',
    many: 'recalculated',
    tone: 'recalc',
    help: 'Same formula, new result, because something it depends on changed.',
  },
  {
    key: 'items',
    one: 'other item changed',
    many: 'other items changed',
    tone: 'sheet',
    help: 'Something besides the cells or the text: a defined name, a note, a rule, a header or the like.',
  },
];

export const DOCX_KINDS: KindDef[] = [
  {
    key: 'paraModified',
    one: 'paragraph edited',
    many: 'paragraphs edited',
    tone: 'formula',
    help: 'Words changed inside the paragraph.',
  },
  {
    key: 'paraInserted',
    one: 'paragraph inserted',
    many: 'paragraphs inserted',
    tone: 'ins',
    help: 'A new paragraph.',
  },
  {
    key: 'paraDeleted',
    one: 'paragraph deleted',
    many: 'paragraphs deleted',
    tone: 'del',
    help: 'A paragraph was removed.',
  },
  {
    key: 'paraMoved',
    one: 'paragraph moved',
    many: 'paragraphs moved',
    tone: 'move',
    help: 'The same paragraph in a different place (any wording changes inside it are marked too).',
  },
  {
    key: 'items',
    one: 'other item changed',
    many: 'other items changed',
    tone: 'sheet',
    help: 'Something besides the cells or the text: a defined name, a note, a rule, a header or the like.',
  },
];

/**
 * The count fields of an engine diff's `counts`: a workbook diff reports cells,
 * rows, columns and sheets, a document diff reports paragraphs. Listed by name
 * (rather than as a string index) so the engine's count interfaces fit as they are.
 */
export type DiffCountKey =
  | 'input'
  | 'formula'
  | 'hardcoded'
  | 'format'
  | 'recalc'
  | 'rowsInserted'
  | 'rowsDeleted'
  | 'colsInserted'
  | 'colsDeleted'
  | 'sheetsAdded'
  | 'sheetsRemoved'
  | 'sheetsRenamed'
  | 'modified'
  | 'inserted'
  | 'deleted'
  | 'moved'
  | 'items';

export type DiffCountsLike = Partial<Record<DiffCountKey, number>>;

/** Count of each kind from an engine diff's `counts` (workbook or document). */
export function kindCounts(
  kind: 'xlsx' | 'docx',
  counts: DiffCountsLike | null | undefined,
): Partial<Record<KindKey, number>> {
  if (!counts) return {};
  if (kind === 'docx') {
    return {
      paraModified: counts.modified ?? 0,
      paraInserted: counts.inserted ?? 0,
      paraDeleted: counts.deleted ?? 0,
      paraMoved: counts.moved ?? 0,
      items: counts.items ?? 0,
    };
  }
  // the engine counts a formula typed over as a formula change too; show it under its own kind only
  const hard = counts.hardcoded ?? 0;
  return {
    formula: Math.max(0, (counts.formula ?? 0) - hard),
    hardcoded: hard,
    input: counts.input ?? 0,
    format: counts.format ?? 0,
    recalc: counts.recalc ?? 0,
    rowsInserted: counts.rowsInserted ?? 0,
    rowsDeleted: counts.rowsDeleted ?? 0,
    colsInserted: counts.colsInserted ?? 0,
    colsDeleted: counts.colsDeleted ?? 0,
    sheetsAdded: counts.sheetsAdded ?? 0,
    sheetsRemoved: counts.sheetsRemoved ?? 0,
    sheetsRenamed: counts.sheetsRenamed ?? 0,
    items: counts.items ?? 0,
  };
}

export interface KindChip extends KindDef {
  n: number;
  text: string;
}

/** The non-zero kinds, in reading order, each with its text ("4 formulas changed"). */
export function kindChips(
  kind: 'xlsx' | 'docx',
  counts: DiffCountsLike | null | undefined,
): KindChip[] {
  const byKind = kindCounts(kind, counts);
  return (kind === 'docx' ? DOCX_KINDS : XLSX_KINDS).flatMap((def) => {
    const n = byKind[def.key] ?? 0;
    if (n <= 0) return [];
    return [{ ...def, n, text: `${n.toLocaleString('en-US')} ${n === 1 ? def.one : def.many}` }];
  });
}
