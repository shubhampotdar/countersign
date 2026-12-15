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
  | 'rowsAdded'
  | 'rowsDeleted'
  | 'colsInserted'
  | 'colsAdded'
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
    key: 'rowsAdded',
    one: 'row added at the end',
    many: 'rows added at the end',
    tone: 'ins',
    help: 'A row holding something, past the end of what the earlier version had. Nothing below it moves.',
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
    key: 'colsAdded',
    one: 'column added at the end',
    many: 'columns added at the end',
    tone: 'ins',
    help: 'A column holding something, past the end of what the earlier version had. Nothing beside it moves.',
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
 * The count fields of an engine diff's `counts` that a kind is shown from: a workbook diff reports
 * cells, rows, columns and sheets, a document diff reports paragraphs. Listed by name (rather than as
 * a string index) so the engine's count interfaces fit as they are.
 */
export type DiffCountKey =
  | 'input'
  | 'formulaOnly'
  | 'hardcoded'
  | 'format'
  | 'recalc'
  | 'rowsInserted'
  | 'rowsAdded'
  | 'rowsDeleted'
  | 'colsInserted'
  | 'colsAdded'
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

/**
 * Which count each kind is shown from. Every one is a number the engine counted: a formula changed
 * is `formulaOnly` (the engine leaves out formulas typed over, which have a kind of their own), and
 * a line added past the end of the data is `rowsAdded` or `colsAdded`, not an insertion.
 */
const XLSX_FIELD: Partial<Record<KindKey, DiffCountKey>> = {
  formula: 'formulaOnly',
  hardcoded: 'hardcoded',
  input: 'input',
  format: 'format',
  recalc: 'recalc',
  rowsInserted: 'rowsInserted',
  rowsAdded: 'rowsAdded',
  rowsDeleted: 'rowsDeleted',
  colsInserted: 'colsInserted',
  colsAdded: 'colsAdded',
  colsDeleted: 'colsDeleted',
  sheetsAdded: 'sheetsAdded',
  sheetsRemoved: 'sheetsRemoved',
  sheetsRenamed: 'sheetsRenamed',
  items: 'items',
};

const DOCX_FIELD: Partial<Record<KindKey, DiffCountKey>> = {
  paraModified: 'modified',
  paraInserted: 'inserted',
  paraDeleted: 'deleted',
  paraMoved: 'moved',
  items: 'items',
};

/**
 * Count of each kind from an engine diff's `counts` (workbook or document), as the engine counted
 * it. A kind whose count the answer does not carry is left out: not known, never 0.
 */
export function kindCounts(
  kind: 'xlsx' | 'docx',
  counts: DiffCountsLike | null | undefined,
): Partial<Record<KindKey, number>> {
  if (!counts) return {};
  const fields = kind === 'docx' ? DOCX_FIELD : XLSX_FIELD;
  return Object.fromEntries(
    Object.entries(fields).flatMap(([key, field]) => {
      const n = counts[field];
      return typeof n === 'number' ? [[key, n]] : [];
    }),
  );
}

export interface KindChip extends KindDef {
  /** the engine's count; null when the answer does not carry it */
  n: number | null;
  text: string;
}

/**
 * The kinds present, in reading order, each with its text ("4 formulas changed"). A kind whose count
 * the answer does not carry is shown as not known ("formulas changed: not known"), never left out as
 * if it were 0.
 */
export function kindChips(
  kind: 'xlsx' | 'docx',
  counts: DiffCountsLike | null | undefined,
): KindChip[] {
  if (!counts) return [];
  const byKind = kindCounts(kind, counts);
  return (kind === 'docx' ? DOCX_KINDS : XLSX_KINDS).flatMap<KindChip>((def) => {
    const n = byKind[def.key];
    if (n === undefined) return [{ ...def, n: null, text: `${def.many}: not known` }];
    if (n <= 0) return [];
    return [{ ...def, n, text: `${n.toLocaleString('en-US')} ${n === 1 ? def.one : def.many}` }];
  });
}

/**
 * The kind of a row, column or sheet change, as the engine and the evidence pack name it
 * ("row-inserted", "sheet-renamed"); a line added past the end of the data is its own kind.
 * Null for a name this table does not know.
 */
const STRUCTURAL_KIND: Record<string, KindKey> = {
  'row-inserted': 'rowsInserted',
  'row-deleted': 'rowsDeleted',
  'col-inserted': 'colsInserted',
  'col-deleted': 'colsDeleted',
  'sheet-added': 'sheetsAdded',
  'sheet-removed': 'sheetsRemoved',
  'sheet-renamed': 'sheetsRenamed',
};

export function structuralKindKey(change: { kind: string; atEnd?: true }): KindKey | null {
  if (change.atEnd && change.kind === 'row-inserted') return 'rowsAdded';
  if (change.atEnd && change.kind === 'col-inserted') return 'colsAdded';
  return STRUCTURAL_KIND[change.kind] ?? null;
}

/** One change of a kind in words, as the pages say it ("row added at the end"). */
export function kindName(key: KindKey): string {
  return [...XLSX_KINDS, ...DOCX_KINDS].find((kind) => kind.key === key)?.one ?? key;
}
