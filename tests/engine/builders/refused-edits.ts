/**
 * The edits the engine refuses on purpose, as Excel refuses them: a value
 * typed into a cell a merged range covers (merge-covered.test.ts), a new name
 * typed over a table's header (table-header.test.ts), a row edit that cuts
 * an array formula, a spill or a data table (array-cut.test.ts). Generated
 * edits leave these out; their own tests cover them.
 */
import { DEFAULT_LIMITS } from '../../../src/engine/common/limits';
import { parseA1 } from '../../../src/engine/xlsx/a1';
import { coveredByMerge, type CellEdit } from '../../../src/engine/xlsx/edits';
import { readWorkbook } from '../../../src/engine/xlsx/parse';
import { cutByRowEdit } from '../../../src/engine/xlsx/spans';
import { headerAt, tablesOf } from '../../../src/engine/xlsx/tables';
import type { WorkbookModel } from '../../../src/engine/xlsx/types';
import { parseUserInput } from '../../../src/engine/xlsx/values';

/** Whether the engine refuses `edit` on this file (its model and its bytes). */
export function refusedEdit(model: WorkbookModel, file: Buffer): (edit: CellEdit) => boolean {
  const tables = tablesOf(readWorkbook(file, DEFAULT_LIMITS), DEFAULT_LIMITS);
  return (edit) => {
    const sheet = model.sheets.find((one) => one.name === edit.sheet);
    if (!sheet) return false;
    if (edit.kind === 'set') {
      const at = parseA1(edit.addr);
      if (coveredByMerge(edit, at, sheet.merges)) return true;
      const header = headerAt(tables.get(sheet.name), at.r, at.c);
      const typed = parseUserInput(edit.input);
      return (
        !!header && (typed.formula !== undefined || String(typed.value ?? '') !== header.column)
      );
    }
    return !!cutByRowEdit(sheet, edit.kind, edit.row);
  };
}
