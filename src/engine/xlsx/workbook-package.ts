/** Reading a workbook's package, apart from the model, so what reads its parts needs no parser. */
import { type Package, readPackage } from '../common/archive';
import { InvalidFileError } from '../common/errors';
import type { Limits } from '../common/limits';
import { WORKBOOK_PART, workbookSizeCheck } from './size-check';

/** Packages read with the workbook profile, the only ones ExcelJS may be given. */
const workbookPackages = new WeakSet<Package>();

/** Read a workbook's package once: every limit on what it declares is checked here. */
export function readWorkbook(buf: Uint8Array, limits: Limits): Package {
  const pkg = readPackage(buf, limits, workbookSizeCheck(limits));
  if (!pkg.has(WORKBOOK_PART))
    throw new InvalidFileError('wrong-kind', 'This file is not an Excel workbook.');
  workbookPackages.add(pkg);
  return pkg;
}

/** Whether `readWorkbook` read the package. */
export const isWorkbookPackage = (pkg: Package): boolean => workbookPackages.has(pkg);
