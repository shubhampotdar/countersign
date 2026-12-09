/**
 * "Bayview Medical Portfolio": a three-building medical office acquisition model,
 * built from code so every seeded version can differ from the previous one in
 * exactly the intended ways (rows, columns, sheets, formulas, inputs, formats).
 *
 * About 3,400 formula cells across 10 to 12 sheets: a 48-tenant rent roll, a
 * 120-month cash flow, a monthly debt schedule, a capital plan, a sensitivity
 * grid and returns. Every formula is written the way Excel would hold it after
 * the structural edit (inserted rows widen SUM ranges, renamed sheets are
 * renamed inside formulas, and so on).
 *
 *   bayview/config.ts     the buildings, tenants, projects and inputs a version is built from
 *   bayview/layout.ts     where each row, column and cross-sheet reference sits
 *   bayview/tables.ts     the input tables
 *   bayview/cash-flow.ts  the calculating sheets
 */
import ExcelJS from 'exceljs';
import { calculatedXlsx } from './xl';
import { BayviewLayout } from './bayview/layout';
import {
  writeAnnualCashFlow,
  writeDebt,
  writeMonthlyCashFlow,
  writeReturns,
  writeSensitivity,
  writeSummary,
} from './bayview/cash-flow';
import {
  writeAssumptions,
  writeCapitalPlan,
  writeLeaseExpirations,
  writeLenderQuotes,
  writeProperties,
  writeRentRoll,
  writeSaleComps,
  writeTenantCredit,
} from './bayview/tables';
import type { BayviewConfig } from './bayview/config';

export {
  baseConfig,
  cloneBayview,
  makeTenant,
  type BayviewConfig,
  type Tenant,
} from './bayview/config';

type SheetOptions = Partial<ExcelJS.AddWorksheetOptions>;

function frozenRows(ySplit: number): SheetOptions {
  return { views: [{ state: 'frozen', ySplit }] };
}

/** Header rows and the label column stay in view while scrolling. */
function frozenRowsAndLabels(ySplit: number): SheetOptions {
  return { views: [{ state: 'frozen', xSplit: 1, ySplit }] };
}

export async function buildBayview(cfg: BayviewConfig): Promise<Buffer> {
  const layout = new BayviewLayout(cfg);
  const names = layout.sheets;
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Harbor Way Partners';
  wb.created = new Date('2026-10-20T09:00:00Z');

  // every sheet is added first, so they are in workbook order whatever order they are filled in
  const summary = wb.addWorksheet(names.summary, frozenRows(3));
  const assumptions = wb.addWorksheet(names.assumptions, frozenRows(2));
  const properties = wb.addWorksheet(names.properties);
  const rentRoll = wb.addWorksheet(names.rentRoll, frozenRowsAndLabels(layout.rentRollRow.header));
  const expirations = cfg.sheets.expirations ? wb.addWorksheet(names.expirations) : null;
  const tenantCredit = cfg.sheets.tenantCredit ? wb.addWorksheet(names.tenantCredit) : null;
  const monthly = wb.addWorksheet(names.monthly, frozenRowsAndLabels(5));
  const annual = wb.addWorksheet(names.annual, frozenRowsAndLabels(4));
  const debt = wb.addWorksheet(names.debt, frozenRows(5));
  const capex = wb.addWorksheet(names.capex, frozenRows(layout.capexRow.header));
  const sensitivity = wb.addWorksheet(names.sensitivity);
  const returns = wb.addWorksheet(names.returns);
  const saleComps = cfg.sheets.saleComps ? wb.addWorksheet(names.saleComps) : null;
  const lenderQuotes = cfg.sheets.lenderQuotes ? wb.addWorksheet(names.lenderQuotes) : null;

  writeAssumptions(assumptions, cfg, layout);
  writeProperties(properties, cfg, layout);
  writeRentRoll(rentRoll, cfg, layout);
  if (expirations) writeLeaseExpirations(expirations, layout);
  if (tenantCredit) writeTenantCredit(tenantCredit, layout);
  writeMonthlyCashFlow(monthly, cfg, layout);
  writeAnnualCashFlow(annual, cfg, layout);
  writeDebt(debt, cfg, layout);
  writeCapitalPlan(capex, cfg, layout);
  writeReturns(returns, cfg, layout);
  writeSensitivity(sensitivity, layout);
  writeSummary(summary, cfg, layout);
  if (saleComps) writeSaleComps(saleComps);
  if (lenderQuotes) writeLenderQuotes(lenderQuotes);

  return calculatedXlsx(wb);
}
