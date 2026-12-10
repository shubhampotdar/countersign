/**
 * The kinds of change beyond cells and paragraphs, as the engine lists them on a diff (one list
 * per family: defined names, cell notes, headers and footers, notes …), named for a person and
 * grouped one section per kind. A list the engine did not send is read as empty.
 */
import type { DocDiff, WorkbookDiff } from '../../../shared/api/engine';

export const WORKBOOK_ITEM_LISTS = [
  'sheetOrder',
  'sheetVisibility',
  'definedNames',
  'cellNotes',
  'dataValidations',
  'conditionalFormats',
  'tables',
] as const;
export const DOC_ITEM_LISTS = ['headersFooters', 'notes'] as const;

type WorkbookList = (typeof WORKBOOK_ITEM_LISTS)[number];
type DocList = (typeof DOC_ITEM_LISTS)[number];

export type ItemChange =
  NonNullable<WorkbookDiff[WorkbookList]>[number] | NonNullable<DocDiff[DocList]>[number];
export type ItemKind = ItemChange['kind'];

/** Each kind's section title, in the order sections appear. */
const KIND_TITLES: Record<ItemKind, string> = {
  sheetOrder: 'Sheet order',
  sheetVisibility: 'Sheet visibility',
  definedName: 'Defined names',
  cellNote: 'Cell notes',
  dataValidation: 'Data validation rules',
  conditionalFormat: 'Conditional formats',
  table: 'Tables',
  header: 'Headers',
  footer: 'Footers',
  footnote: 'Footnotes',
  endnote: 'Endnotes',
};

/** One item's kind, for a person: "Defined name". */
const KIND_NAMES: Record<ItemKind, string> = {
  sheetOrder: 'Sheet order',
  sheetVisibility: 'Sheet visibility',
  definedName: 'Defined name',
  cellNote: 'Cell note',
  dataValidation: 'Data validation rule',
  conditionalFormat: 'Conditional format',
  table: 'Table',
  header: 'Header',
  footer: 'Footer',
  footnote: 'Footnote',
  endnote: 'Endnote',
};

function isItemKind(kind: string): kind is ItemKind {
  return Object.hasOwn(KIND_NAMES, kind);
}

/** A kind as the evidence pack names it (any string), in words; a kind added later in plain words. */
export function itemKindName(kind: string): string {
  return isItemKind(kind) ? KIND_NAMES[kind] : kindName(kind);
}

export interface ItemSection {
  kind: ItemKind;
  title: string;
  items: ItemChange[];
}

function sectionsOf(items: readonly ItemChange[]): ItemSection[] {
  return (Object.keys(KIND_TITLES) as ItemKind[]).flatMap((kind) => {
    const ofKind = items.filter((item) => item.kind === kind);
    return ofKind.length ? [{ kind, title: KIND_TITLES[kind], items: ofKind }] : [];
  });
}

export function workbookItemSections(diff: WorkbookDiff): ItemSection[] {
  return sectionsOf(WORKBOOK_ITEM_LISTS.flatMap((list): ItemChange[] => diff[list] ?? []));
}

export function docItemSections(diff: DocDiff): ItemSection[] {
  return sectionsOf(DOC_ITEM_LISTS.flatMap((list): ItemChange[] => diff[list] ?? []));
}

/** A sheet name as a formula would write it: quoted when it is more than letters and digits. */
export function cellReference(sheet: string, address: string): string {
  const name = /^[A-Za-z_][\w.]*$/.test(sheet) ? sheet : `'${sheet.replaceAll("'", "''")}'`;
  return `${name}!${address}`;
}

/** A kind's camel-case or hyphenated name in words: "definedName" or "defined-name" → "Defined name". */
export function kindName(kind: string): string {
  const words = kind
    .replace(/([a-z0-9])([A-Z])/g, '$1 $2')
    .replace(/[-_]+/g, ' ')
    .trim()
    .toLowerCase();
  return words.charAt(0).toUpperCase() + words.slice(1);
}
