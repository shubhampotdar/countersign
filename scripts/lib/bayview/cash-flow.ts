/**
 * The calculating sheets of the Bayview model: the 120-month cash flow, its annual roll-up, the
 * monthly loan schedule, the returns, the sensitivity grids and the summary. Nothing here is
 * typed in except the broker's growth schedule; everything reads the input tables.
 */
import type ExcelJS from 'exceljs';
import { colToLetters } from '../../../src/engine';
import {
  GREY_TEXT,
  MONTH,
  MULT,
  NAVY,
  NUM,
  NUM1,
  PCT1,
  PCT2,
  USD,
  USD2,
  WHITE,
  header,
  put,
  restyle,
  section,
  title,
  totalRow,
} from '../xl';
import type { BayviewConfig } from './config';
import {
  DEBT_COL,
  DEBT_ROW_FIRST,
  DEBT_ROW_LAST,
  DEBT_ROW_TOTAL,
  EXPIRY_ROW_FIRST,
  MONTHLY_ROW,
  MONTHS,
  MONTH_COL_FIRST,
  MONTH_COL_LAST,
  RETURNS_COL_FIRST,
  RETURNS_COL_LAST,
  RETURNS_ROW,
  YEARS,
  YEAR_COL_FIRST,
  YEAR_COL_LAST,
  cellRef,
  quoteSheet,
  rangeRef,
  type AssumptionKey,
  type BayviewLayout,
  type CashFlowLine,
} from './layout';

const YEAR_HEADING = '"Year "0';
/** Coverage below this is flagged red on the annual cash flow: the lenders' usual minimum. */
const MIN_DSCR = '1.3';
/** Highlight of the headline returns on the summary in the investment-committee formatting. */
const IC_HEADLINE_FILL = 'FFFFF4D6';

/** The cash flow lines in order, labelled the same on the monthly and annual sheets. */
const CASH_FLOW_LINES: Array<{ key: CashFlowLine; label: string; total?: boolean }> = [
  { key: 'gpr', label: 'Gross potential rent' },
  { key: 'vac', label: 'Vacancy & credit loss' },
  { key: 'recov', label: 'Expense recoveries' },
  { key: 'egr', label: 'Effective gross revenue', total: true },
  { key: 'opex', label: 'Operating expenses' },
  { key: 'mgmt', label: 'Management fee' },
  { key: 'topex', label: 'Total operating expenses', total: true },
  { key: 'noi', label: 'Net operating income', total: true },
  { key: 'capex', label: 'Capital projects' },
  { key: 'reserves', label: 'Capital reserves' },
  { key: 'cfbds', label: 'Cash flow before debt service', total: true },
  { key: 'interest', label: 'Interest' },
  { key: 'principal', label: 'Principal' },
  { key: 'cfads', label: 'Cash flow after debt service', total: true },
];

/** The formula of one cash flow line in the month column `col` (letters). */
function monthlyFormula(
  line: CashFlowLine,
  col: string,
  cfg: BayviewConfig,
  layout: BayviewLayout,
): string {
  const M = MONTHLY_ROW;
  const at = (row: CashFlowLine): string => `${col}${M[row]}`;
  const yearFromClosing = `${col}$${M.year}`;
  const input = (key: AssumptionKey): string => layout.input(key);
  switch (line) {
    case 'gpr': {
      if (cfg.growth === 'flat') {
        return `=${layout.rentTotal}/12*(1+${input('growth')})^(${yearFromClosing}-1)`;
      }
      const index = layout.annualRow.index;
      const rentIndex = rangeRef(layout.sheets.annual, index, YEAR_COL_FIRST, index, YEAR_COL_LAST);
      return `=${layout.rentTotal}/12*INDEX(${rentIndex},1,${yearFromClosing})`;
    }
    case 'vac':
      return `=-${at('gpr')}*${input('vacancy')}`;
    case 'recov':
      return `=-${at('opex')}*${input('recoveries')}`;
    case 'egr':
      return `=${at('gpr')}+${at('vac')}+${at('recov')}`;
    case 'opex':
      return `=-${layout.propertyOpexTotal}/12*(1+${input('expGrowth')})^(${yearFromClosing}-1)`;
    case 'mgmt':
      return cfg.mgmtFeeOnCollected
        ? `=-(${at('gpr')}+${at('vac')})*${input('mgmt')}`
        : `=-${at('egr')}*${input('mgmt')}`;
    case 'topex':
      return `=${at('opex')}+${at('mgmt')}`;
    case 'noi':
      return `=${at('egr')}+${at('topex')}`;
    case 'capex': {
      const total = layout.capexRow.total;
      const first = layout.capexCols.y1;
      const byYear = rangeRef(layout.sheets.capex, total, first, total, first + YEARS - 1);
      return `=-INDEX(${byYear},1,${yearFromClosing})/12`;
    }
    case 'reserves':
      return `=-${layout.propertySfTotal}*${input('reserve')}/12`;
    case 'cfbds':
      return `=${at('noi')}+${at('capex')}+${at('reserves')}`;
    case 'interest':
    case 'principal': {
      const debtCol = DEBT_COL[line];
      const schedule = rangeRef(
        layout.sheets.debt,
        DEBT_ROW_FIRST,
        debtCol,
        DEBT_ROW_LAST,
        debtCol,
      );
      return `=-INDEX(${schedule},${col}$${M.month})`;
    }
    case 'cfads':
      return `=${at('cfbds')}+${at('interest')}+${at('principal')}`;
  }
}

export function writeMonthlyCashFlow(
  ws: ExcelJS.Worksheet,
  cfg: BayviewConfig,
  layout: BayviewLayout,
): void {
  const M = MONTHLY_ROW;
  ws.columns = [{ width: 32 }, ...Array.from({ length: MONTHS }, () => ({ width: 12 }))];
  title(ws, 'Monthly Cash Flow', '120 months from closing · rolls up to the annual cash flow');
  put(ws, M.month, 1, 'Month', { bold: true });
  put(ws, M.year, 1, 'Year');
  put(ws, M.date, 1, 'Month ending');
  for (let month = 1; month <= MONTHS; month++) {
    const col = MONTH_COL_FIRST + month - 1;
    const letters = colToLetters(col);
    put(ws, M.month, col, month, { bold: true, fmt: '"Month "0', align: 'right' });
    put(ws, M.year, col, `=ROUNDUP(${letters}${M.month}/12,0)`, { fmt: '0' });
    put(ws, M.date, col, `=EOMONTH(${layout.input('closingDate')},${letters}${M.month})`, {
      fmt: MONTH,
    });
    for (const { key } of CASH_FLOW_LINES) {
      const typedOver = key === 'opex' ? cfg.hardcodeOpex?.[month - 1] : undefined;
      put(ws, M[key], col, typedOver ?? monthlyFormula(key, letters, cfg, layout), { fmt: USD });
    }
  }
  for (const { key, label, total } of CASH_FLOW_LINES) {
    put(ws, M[key], 1, label);
    if (total) totalRow(ws, M[key], MONTH_COL_LAST);
  }
}

export function writeAnnualCashFlow(
  ws: ExcelJS.Worksheet,
  cfg: BayviewConfig,
  layout: BayviewLayout,
): void {
  const A = layout.annualRow;
  const monthly = layout.sheets.monthly;
  ws.columns = [{ width: 34 }, ...Array.from({ length: YEARS }, () => ({ width: 14 }))];
  title(ws, 'Annual Cash Flow', 'Sum of the monthly cash flow by year from closing');
  put(ws, A.year, 1, 'Year', { bold: true });
  put(ws, A.yearEnd, 1, 'Year ending');
  if (cfg.growth === 'schedule') {
    put(ws, A.sched, 1, 'Rent growth (broker schedule)');
    put(ws, A.index, 1, 'Rent index');
  }
  const monthYears = rangeRef(
    monthly,
    MONTHLY_ROW.year,
    MONTH_COL_FIRST,
    MONTHLY_ROW.year,
    MONTH_COL_LAST,
  );
  const monthsOf = (line: CashFlowLine): string => {
    const row = MONTHLY_ROW[line];
    return `${quoteSheet(monthly)}!$${colToLetters(MONTH_COL_FIRST)}${row}:$${colToLetters(MONTH_COL_LAST)}${row}`;
  };
  for (let year = 1; year <= YEARS; year++) {
    const col = YEAR_COL_FIRST + year - 1;
    const letters = colToLetters(col);
    put(ws, A.year, col, year, { fmt: YEAR_HEADING, bold: true, align: 'right' });
    put(ws, A.yearEnd, col, `=YEAR(${layout.input('closingDate')})+${letters}${A.year}`, {
      fmt: '0',
    });
    if (cfg.growth === 'schedule') {
      put(ws, A.sched, col, cfg.growthSchedule[year - 1], { input: true, fmt: PCT2 });
      // the index starts at 1 and compounds each year's growth
      const index = year === 1 ? 1 : `=${colToLetters(col - 1)}${A.index}*(1+${letters}${A.sched})`;
      put(ws, A.index, col, index, { fmt: '0.0000', input: year === 1 });
    }
    for (const { key } of CASH_FLOW_LINES) {
      const typedOver = key === 'interest' && year === 1 ? cfg.hardcodeInterestY1 : undefined;
      const yearTotal = `=SUMIF(${monthYears},${letters}$${A.year},${monthsOf(key)})`;
      put(ws, A[key], col, typedOver ?? yearTotal, { fmt: USD });
    }
    put(ws, A.ds, col, `=-(${letters}${A.interest}+${letters}${A.principal})`, { fmt: USD });
    put(ws, A.dscr, col, `=${letters}${A.noi}/${letters}${A.ds}`, { fmt: MULT });
    put(ws, A.dy, col, `=${letters}${A.noi}/${layout.input('loan')}`, { fmt: PCT1 });
    put(ws, A.coc, col, `=${letters}${A.cfads}/${layout.input('su_equity')}`, { fmt: PCT1 });
  }
  for (const { key, label, total } of CASH_FLOW_LINES) {
    put(ws, A[key], 1, label);
    if (total) totalRow(ws, A[key], YEAR_COL_LAST);
  }
  put(ws, A.ds, 1, 'Debt service');
  put(ws, A.dscr, 1, 'Debt service coverage');
  put(ws, A.dy, 1, 'Debt yield');
  put(ws, A.coc, 1, 'Cash-on-cash return');
  ws.addConditionalFormatting({
    ref: `${colToLetters(YEAR_COL_FIRST)}${A.dscr}:${colToLetters(YEAR_COL_LAST)}${A.dscr}`,
    rules: [
      {
        type: 'cellIs',
        operator: 'lessThan',
        priority: 1,
        formulae: [MIN_DSCR],
        style: {
          font: { color: { argb: 'FF9C0006' }, bold: true },
          fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFFC7CE' } },
        },
      },
    ],
  });
  if (cfg.icFormatting) {
    restyle(ws, A.year, YEAR_COL_FIRST, A.year, YEAR_COL_LAST, { fill: NAVY, color: WHITE });
  }
}

export function writeDebt(ws: ExcelJS.Worksheet, cfg: BayviewConfig, layout: BayviewLayout): void {
  const input = (key: AssumptionKey): string => layout.input(key);
  ws.columns = [
    { width: 9 },
    { width: 12 },
    { width: 16 },
    { width: 14 },
    { width: 14 },
    { width: 14 },
    { width: 16 },
  ];
  title(
    ws,
    'Senior Loan Schedule',
    cfg.debt === 'floating'
      ? 'Floating rate: SOFR (capped) plus spread, monthly'
      : 'Fixed rate, monthly; interest-only period then amortizing',
  );
  header(ws, 5, [
    'Month',
    'Date',
    'Beginning balance',
    'Interest',
    'Principal',
    'Payment',
    'Ending balance',
  ]);
  const monthlyRate =
    cfg.debt === 'fixed'
      ? `${input('rate')}/12`
      : `(MIN(${input('sofr')},${input('capStrike')})+${input('spread')})/12`;
  for (let month = 1; month <= MONTHS; month++) {
    const r = DEBT_ROW_FIRST + month - 1;
    put(ws, r, 1, month, { fmt: '0' });
    put(ws, r, 2, `=EOMONTH(${input('closingDate')},A${r})`, { fmt: MONTH });
    put(ws, r, 3, month === 1 ? `=${input('loan')}` : `=G${r - 1}`, { fmt: USD });
    put(ws, r, 4, `=C${r}*${monthlyRate}`, { fmt: USD });
    put(ws, r, 5, `=F${r}-D${r}`, { fmt: USD });
    // interest only for the first months, then the level amortizing payment
    put(ws, r, 6, `=IF(A${r}<=${input('io')},D${r},${input('pmt')})`, { fmt: USD });
    put(ws, r, 7, `=C${r}-E${r}`, { fmt: USD });
  }
  put(ws, DEBT_ROW_TOTAL, 1, 'Total');
  // interest, principal and payment
  for (const col of [4, 5, 6]) {
    const letter = colToLetters(col);
    put(ws, DEBT_ROW_TOTAL, col, `=SUM(${letter}${DEBT_ROW_FIRST}:${letter}${DEBT_ROW_LAST})`, {
      fmt: USD,
    });
  }
  totalRow(ws, DEBT_ROW_TOTAL, 7);
}

const RETURNS_LABELS: Array<[keyof typeof RETURNS_ROW, string]> = [
  ['price', 'Purchase price'],
  ['cc', 'Closing costs'],
  ['loan', 'Loan proceeds'],
  ['cfbds', 'Cash flow before debt service'],
  ['ds', 'Debt service'],
  ['sale', 'Gross sale price'],
  ['selling', 'Selling costs'],
  ['repay', 'Loan repayment'],
  ['unlev', 'Unlevered cash flow'],
  ['lev', 'Levered cash flow'],
  ['uirr', 'Unlevered IRR'],
  ['lirr', 'Levered IRR'],
  ['mult', 'Equity multiple'],
  ['npv', 'NPV at discount rate'],
  ['profit', 'Profit'],
  ['peak', 'Peak equity'],
];

export function writeReturns(
  ws: ExcelJS.Worksheet,
  cfg: BayviewConfig,
  layout: BayviewLayout,
): void {
  const R = RETURNS_ROW;
  const annual = quoteSheet(layout.sheets.annual);
  const last = colToLetters(RETURNS_COL_LAST);
  const irrFormat = cfg.icFormatting ? PCT2 : PCT1;
  ws.columns = [{ width: 34 }, ...Array.from({ length: YEARS + 1 }, () => ({ width: 14 }))];
  title(ws, 'Returns', 'Unlevered and levered cash flows, sale at the end of year 10');
  put(ws, R.year, 1, 'Year', { bold: true });
  for (const [key, label] of RETURNS_LABELS) put(ws, R[key], 1, label);
  for (let year = 0; year <= YEARS; year++) {
    const col = RETURNS_COL_FIRST + year;
    const letters = colToLetters(col);
    // year n on Annual CF is one column to the left of year n here, which starts at year 0
    const annualCol = colToLetters(col - 1);
    put(ws, R.year, col, year, { fmt: YEAR_HEADING, bold: true, align: 'right' });
    if (year === 0) {
      put(ws, R.price, col, `=-${layout.input('su_price')}`, { fmt: USD });
      put(ws, R.cc, col, `=-${layout.input('su_cc')}`, { fmt: USD });
      put(ws, R.loan, col, `=${layout.input('su_loan')}`, { fmt: USD });
    } else {
      put(ws, R.cfbds, col, `=${annual}!${annualCol}${layout.annualRow.cfbds}`, { fmt: USD });
      put(ws, R.ds, col, `=-${annual}!${annualCol}${layout.annualRow.ds}`, { fmt: USD });
    }
    if (year === YEARS) {
      const exitNoi = cfg.exitOnForwardNoi ? layout.forwardNoi : layout.yearTenNoi;
      put(ws, R.sale, col, `=${exitNoi}/${layout.input('exitCap')}`, { fmt: USD });
      put(ws, R.selling, col, `=-${letters}${R.sale}*${layout.input('selling')}`, { fmt: USD });
      put(ws, R.repay, col, `=-${layout.loanAtExit}`, { fmt: USD });
    }
    const unlevered = [R.price, R.cc, R.cfbds, R.sale, R.selling]
      .map((row) => `${letters}${row}`)
      .join('+');
    put(ws, R.unlev, col, `=${unlevered}`, { fmt: USD });
    put(ws, R.lev, col, `=SUM(${letters}${R.price}:${letters}${R.repay})`, { fmt: USD });
  }
  totalRow(ws, R.lev, RETURNS_COL_LAST);
  put(ws, R.uirr, 2, `=IRR(B${R.unlev}:${last}${R.unlev})`, { fmt: irrFormat });
  put(ws, R.lirr, 2, `=IRR(B${R.lev}:${last}${R.lev})`, { fmt: irrFormat, bold: true });
  put(ws, R.mult, 2, `=SUM(C${R.lev}:${last}${R.lev})/-B${R.lev}`, { fmt: MULT });
  put(ws, R.npv, 2, `=NPV(${layout.input('discount')},C${R.lev}:${last}${R.lev})+B${R.lev}`, {
    fmt: USD,
  });
  put(ws, R.profit, 2, `=SUM(B${R.lev}:${last}${R.lev})`, { fmt: USD });
  put(ws, R.peak, 2, `=-B${R.lev}`, { fmt: USD });
}

// The sensitivity grids: NOI at exit moved from -15% to +15% across, exit cap rates from 5.50% to
// 7.00% down.
const GRID_SIZE = 7;
const NOI_SHIFT_FIRST = -0.15;
const NOI_SHIFT_STEP = 0.05;
const EXIT_CAP_FIRST = 0.055;
const EXIT_CAP_STEP = 0.0025;
/** The grids' first column (C); column B holds the exit cap rates. */
const GRID_COL_FIRST = 3;

export function writeSensitivity(ws: ExcelJS.Worksheet, layout: BayviewLayout): void {
  ws.columns = [
    { width: 36 },
    { width: 14 },
    ...Array.from({ length: GRID_SIZE }, () => ({ width: 13 })),
  ];
  title(
    ws,
    'Sensitivity',
    'Exit cap rate against NOI at exit (closed form, from the annual cash flow)',
  );
  const cfads = layout.annualRow.cfads;
  // B5 to B9, the terms of the closed form the grids below compute
  const terms: Array<[string, string, string]> = [
    [
      'Cash flow after debt service, years 1–10',
      `=SUM(${cellRef(layout.sheets.annual, cfads, YEAR_COL_FIRST, false)}:${colToLetters(YEAR_COL_LAST)}${cfads})`,
      USD,
    ],
    ['Forward NOI at exit', `=${layout.forwardNoi}`, USD],
    ['Loan balance at exit', `=${layout.loanAtExit}`, USD],
    ['Sponsor equity', `=${layout.input('su_equity')}`, USD],
    ['Selling costs', `=${layout.input('selling')}`, PCT1],
  ];
  terms.forEach(([label, formula, fmt], i) => {
    put(ws, 5 + i, 1, label);
    put(ws, 5 + i, 2, formula, { fmt });
  });

  const grid = (
    headerRow: number,
    heading: string,
    formula: (col: string, row: number) => string,
    fmt: string,
  ): void => {
    put(ws, headerRow - 1, 1, heading, { bold: true, color: NAVY });
    put(ws, headerRow, 2, 'Exit cap ↓ / NOI →', { italic: true, color: GREY_TEXT });
    for (let j = 0; j < GRID_SIZE; j++) {
      put(ws, headerRow, GRID_COL_FIRST + j, NOI_SHIFT_FIRST + j * NOI_SHIFT_STEP, {
        fmt: '+0%;-0%;0%',
        bold: true,
        align: 'right',
      });
    }
    for (let i = 0; i < GRID_SIZE; i++) {
      const r = headerRow + 1 + i;
      put(ws, r, 2, EXIT_CAP_FIRST + i * EXIT_CAP_STEP, { fmt: PCT2, bold: true, input: true });
      for (let j = 0; j < GRID_SIZE; j++) {
        const col = GRID_COL_FIRST + j;
        put(ws, r, col, formula(colToLetters(col), r), { fmt });
      }
    }
  };
  // exit value = forward NOI x (1 + shift) / cap rate, net of selling costs; less the loan
  grid(
    12,
    'Equity multiple',
    (col, row) => `=($B$5+$B$6*(1+${col}$12)/$B${row}*(1-$B$9)-$B$7)/$B$8`,
    MULT,
  );
  grid(22, 'Profit ($)', (col, row) => `=$B$5+$B$6*(1+${col}$22)/$B${row}*(1-$B$9)-$B$7-$B$8`, USD);
}

type SummaryRow =
  | { kind: 'section'; title: string }
  | { kind: 'value'; label: string; formula: string; fmt: string; note?: string; headline?: true };

const heading = (text: string): SummaryRow => ({ kind: 'section', title: text });

const row = (
  label: string,
  formula: string,
  fmt: string,
  extra: { note?: string; headline?: true } = {},
): SummaryRow => ({ kind: 'value', label, formula, fmt, ...extra });

export function writeSummary(
  ws: ExcelJS.Worksheet,
  cfg: BayviewConfig,
  layout: BayviewLayout,
): void {
  const annual = (line: 'noi' | 'dy' | 'dscr', col = YEAR_COL_FIRST): string =>
    cellRef(layout.sheets.annual, layout.annualRow[line], col, false);
  const returns = (line: keyof typeof RETURNS_ROW): string =>
    `=${cellRef(layout.sheets.returns, RETURNS_ROW[line], 2, false)}`;
  const price = layout.input('price');
  const irrFormat = cfg.icFormatting ? PCT2 : PCT1;

  const rollover = cfg.summaryRollover
    ? [
        row(
          'Rent rolling in 2027–2029',
          `=SUM(${cellRef(layout.sheets.expirations, EXPIRY_ROW_FIRST, 6, false)}:F${EXPIRY_ROW_FIRST + 2})`,
          PCT1,
          { note: 'from the lease expiration schedule' },
        ),
      ]
    : [];
  const goingInBasis = cfg.goingInOnTotalCost ? layout.input('su_uses') : price;
  const rows: SummaryRow[] = [
    heading('Deal'),
    row('Purchase price', `=${price}`, USD),
    row('Price per SF', `=${price}/${layout.propertySfTotal}`, USD2),
    row('Rentable SF', `=${layout.propertySfTotal}`, NUM),
    row('Occupancy', `=${layout.leasedSfTotal}/${layout.propertySfTotal}`, PCT1),
    row('Weighted average lease term (years)', `=${layout.walt}`, NUM1),
    ...rollover,
    heading('Operations'),
    row('Year-1 NOI', `=${annual('noi')}`, USD),
    row('Going-in cap rate', `=${annual('noi')}/${goingInBasis}`, PCT2, {
      note: cfg.goingInOnTotalCost ? 'on total cost including closing costs' : 'on purchase price',
    }),
    heading('Financing'),
    row('Loan amount', `=${layout.input('loan')}`, USD),
    row('Loan-to-value', `=${layout.input('loan')}/${price}`, PCT1),
    row('Year-1 debt yield', `=${annual('dy')}`, PCT1),
    row(
      'Minimum debt service coverage',
      `=MIN(${annual('dscr')}:${colToLetters(YEAR_COL_LAST)}${layout.annualRow.dscr})`,
      MULT,
    ),
    heading('Returns'),
    row('Sponsor equity', `=${layout.input('su_equity')}`, USD),
    row('Levered IRR', returns('lirr'), irrFormat, { headline: true }),
    row('Unlevered IRR', returns('uirr'), irrFormat, { headline: true }),
    row('Equity multiple', returns('mult'), MULT, { headline: true }),
    row('Profit', returns('profit'), USD),
  ];

  ws.columns = [{ width: 40 }, { width: 18 }, { width: 44 }];
  title(
    ws,
    'Bayview Medical Portfolio — Summary',
    'Three medical office buildings · 164,000 SF · San Francisco Bay Area',
  );
  rows.forEach((summaryRow, i) => {
    const r = 4 + i;
    if (summaryRow.kind === 'section') {
      section(ws, r, summaryRow.title, 3);
      return;
    }
    put(ws, r, 1, summaryRow.label);
    put(ws, r, 2, summaryRow.formula, { fmt: summaryRow.fmt });
    if (summaryRow.note) put(ws, r, 3, summaryRow.note, { color: GREY_TEXT });
    if (cfg.icFormatting && summaryRow.headline) {
      restyle(ws, r, 1, r, 2, { bold: true, fill: IC_HEADLINE_FILL });
    }
  });
}
