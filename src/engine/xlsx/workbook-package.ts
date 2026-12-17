/** Reading a workbook's package, apart from the model, so what reads its parts needs no parser. */
import { type Package, readPackage } from '../common/archive';
import { InvalidFileError } from '../common/errors';
import type { Limits } from '../common/limits';
import { mainPartOf, ROOT_RELATIONSHIPS } from '../common/main-part';
import {
  type ExcelJsSpans,
  WORKBOOK_PART,
  type WorkbookCounted,
  workbookSizeCheck,
} from './size-check';

/**
 * Packages read with the workbook profile, the only ones ExcelJS may be
 * given: the cells each stores, and the spans of its parts ExcelJS is not given.
 */
const workbookPackages = new WeakMap<Package, WorkbookCounted>();

/**
 * The packages `readWorkbook` read, by the exact bytes object read (never by
 * what the bytes hold) and the limits read under.
 */
const readBefore = new WeakMap<Uint8Array, { limits: Limits; pkg: Package }>();

/**
 * Read a workbook's package once: every limit on what it declares is checked
 * here. The same bytes object read again under the same limits gives the same
 * package (a package is not changed once read): a merge read each version's
 * bytes for its writer, its parts merge, its items and its check, inflating
 * every part each time, and the written file twice (bar case
 * merge-budget-rebuild). Other bytes, however alike, are read for themselves.
 */
export function readWorkbook(buf: Uint8Array, limits: Limits): Package {
  const before = readBefore.get(buf);
  if (before?.limits === limits) return before.pkg;
  const pkg = readWorkbookNow(buf, limits);
  readBefore.set(buf, { limits, pkg });
  return pkg;
}

function readWorkbookNow(buf: Uint8Array, limits: Limits): Package {
  const counted: WorkbookCounted = { writtenCells: 0, excelJsSpans: new Map() };
  const pkg = readPackage(buf, limits, workbookSizeCheck(limits, counted));
  // the workbook Excel opens, which the root relationships name: refused unless it is the one read here
  // from the file's own bytes: ExcelJS's copy of them holds only the entries read
  const main = mainPartOf(
    pkg
      .content(ROOT_RELATIONSHIPS)
      ?.toString('utf8')
      .replace(/^\uFEFF/, ''),
    limits.depth,
  );
  if (main?.part !== WORKBOOK_PART || !pkg.has(WORKBOOK_PART))
    throw new InvalidFileError('wrong-kind', 'This file is not an Excel workbook.');
  workbookPackages.set(pkg, counted);
  return pkg;
}

/** Whether `readWorkbook` read the package. */
export const isWorkbookPackage = (pkg: Package): boolean => workbookPackages.has(pkg);

/** The cells a package read by `readWorkbook` writes (`<c>`), empty ones with a format included. */
export const writtenCellsOf = (pkg: Package): number | undefined =>
  workbookPackages.get(pkg)?.writtenCells;

/** The spans of each part of a package read by `readWorkbook` that ExcelJS is not given (size-check.ts). */
export const excelJsSpansOf = (pkg: Package): ExcelJsSpans | undefined =>
  workbookPackages.get(pkg)?.excelJsSpans;
