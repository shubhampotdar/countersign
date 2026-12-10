/**
 * The error values Excel has. A cell file holding any other (the calculation
 * engine's #CYCLE! or #ERROR!) is one Excel repairs; the engine never writes
 * one (recalc.ts), and the validator finds one (validate.ts).
 */
export const EXCEL_ERRORS: ReadonlySet<string> = new Set([
  '#NULL!',
  '#DIV/0!',
  '#VALUE!',
  '#REF!',
  '#NAME?',
  '#NUM!',
  '#N/A',
  '#GETTING_DATA',
  '#SPILL!',
  '#CALC!',
  '#FIELD!',
  '#BLOCKED!',
  '#UNKNOWN!',
  '#BUSY!',
  '#CONNECT!',
  '#PYTHON!',
]);
