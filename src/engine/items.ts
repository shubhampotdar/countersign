/**
 * The kinds of change beyond cells and paragraphs (seam 6): defined names,
 * cell notes, data validation, conditional formats, sheet order and
 * visibility, and tables in workbooks; headers, footers, footnotes and endnotes in
 * documents. Each kind arrives as its own list on the workbook or document
 * diff, every item with at least `{ kind, label, before, after }`, `before`
 * and `after` as text a person can read.
 */

/** Kinds of item change on a workbook diff, one list each. */
export type WorkbookItemKind =
  | 'definedName'
  | 'cellNote'
  | 'dataValidation'
  | 'conditionalFormat'
  | 'sheetOrder'
  | 'sheetVisibility'
  | 'table';

/** Kinds of item change on a document diff. */
export type DocumentItemKind = 'header' | 'footer' | 'footnote' | 'endnote';

export type ItemKind = WorkbookItemKind | DocumentItemKind;

/** One item that was added, removed or changed between two versions. */
export interface ItemChange<K extends ItemKind = ItemKind> {
  kind: K;
  /**
   * The item's identity, the same in both versions and unique in its list,
   * e.g. "name:Inputs:TaxRate" or "header:1:first"; merge conflicts on the
   * item carry it in their location
   */
  key: string;
  /** which item, for a person: "TaxRate", "Inputs!B4", "Header (first page), section 2" */
  label: string;
  change: 'added' | 'removed' | 'changed';
  /** the item as text; null when it was added */
  before: string | null;
  /** the item as text; null when it was removed */
  after: string | null;
  /** workbook items on one sheet: that sheet, as the later version names it (the earlier, when removed) */
  sheet?: string;
  /** a cell or range in A1 notation on `sheet`, in the later version's rows and columns (the earlier, when removed) */
  address?: string;
  /** footnotes and endnotes: the 0-based index of the block that refers to it (later version; earlier, when removed) */
  block?: number;
}

/** The lists a workbook diff carries besides its sheets. */
export interface WorkbookItemChanges {
  definedNames: ItemChange<'definedName'>[];
  cellNotes: ItemChange<'cellNote'>[];
  dataValidations: ItemChange<'dataValidation'>[];
  conditionalFormats: ItemChange<'conditionalFormat'>[];
  /** at most one item, keyed "sheetOrder", the sheets' names in order, comma separated */
  sheetOrder: ItemChange<'sheetOrder'>[];
  /** "Visible", "Hidden" or "Very hidden" */
  sheetVisibility: ItemChange<'sheetVisibility'>[];
  /**
   * tables (Insert > Table): each added, removed, or changed in its range,
   * columns, name, header or totals row beyond moving with its cells; before
   * and after read "named Sales; covers A1:C12 on Data; columns Name and Amt;
   * a header row and no totals row" (xlsx/tables-diff.ts)
   */
  tables: ItemChange<'table'>[];
}

/** The lists a document diff carries besides its blocks. */
export interface DocumentItemChanges {
  headersFooters: ItemChange<'header' | 'footer'>[];
  notes: ItemChange<'footnote' | 'endnote'>[];
}

/** Tracked changes a document arrived with; the engine reads them as if accepted. */
export interface TrackedChanges {
  insertions: number;
  deletions: number;
  /** who made them, in order of first appearance, at most 20 */
  authors: string[];
}
