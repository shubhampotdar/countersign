/**
 * The two pieces of ExcelJS the workbook size check calls, so it reads a
 * defined name's ranges exactly as ExcelJS will (see `size-check.ts`).
 */
declare module 'exceljs/lib/utils/col-cache' {
  /** A cell or range as ExcelJS decodes it; any bound may be missing or not a number. */
  export interface DecodedLocation {
    top?: number;
    left?: number;
    bottom?: number;
    right?: number;
  }
  const colCache: { decodeEx(value: string): DecodedLocation };
  export default colCache;
}

declare module 'exceljs/lib/xlsx/xform/book/defined-name-xform' {
  /** Reads one `<definedName>` element: its text becomes `model.ranges`. */
  export default class DefinedNameXform {
    parseOpen(node: { name: string; attributes: Record<string, string> }): boolean;
    parseText(text: string): void;
    parseClose(name: string): boolean;
    model: { ranges: string[] };
  }
}
