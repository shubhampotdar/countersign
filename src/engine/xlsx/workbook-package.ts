/** Reading a workbook's package, apart from the model, so what reads its parts needs no parser. */
import { type Package, readPackage } from '../common/archive';
import { InvalidFileError } from '../common/errors';
import type { Limits } from '../common/limits';
import { mainPartOf, ROOT_RELATIONSHIPS } from '../common/main-part';
import { WORKBOOK_PART, workbookSizeCheck } from './size-check';

/** Packages read with the workbook profile, the only ones ExcelJS may be given, and the cells each writes. */
const workbookPackages = new WeakMap<Package, number>();

/** Read a workbook's package once: every limit on what it declares is checked here. */
export function readWorkbook(buf: Uint8Array, limits: Limits): Package {
  const counted = { writtenCells: 0 };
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
  workbookPackages.set(pkg, counted.writtenCells);
  return pkg;
}

/** Whether `readWorkbook` read the package. */
export const isWorkbookPackage = (pkg: Package): boolean => workbookPackages.has(pkg);

/** The cells a package read by `readWorkbook` writes (`<c>`), empty ones with a format included. */
export const writtenCellsOf = (pkg: Package): number | undefined => workbookPackages.get(pkg);
