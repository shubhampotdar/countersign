/**
 * Where everything sits in the Bayview workbook: the sheet names, the rows and columns of each
 * sheet, and the references formulas use to read from other sheets. It is worked out from the
 * configuration before any cell is written, so a sheet's formulas can point at sheets built after
 * it, and a version that inserts a row or a column moves every formula that reads past it, as the
 * same edit would in Excel.
 */
import { colToLetters } from '../../../src/engine';
import { DATE, MULT, PCT1, PCT2, USD, USD2 } from '../xl';
import { PROP_ORDER, type BayviewConfig, type Inputs, type Tenant } from './config';

export const MONTHS = 120;
export const YEARS = 10;

/** Monthly CF: a column per month, B to DQ. */
export const MONTH_COL_FIRST = 2;
export const MONTH_COL_LAST = MONTH_COL_FIRST + MONTHS - 1;
/** Annual CF: a column per year, B to K. */
export const YEAR_COL_FIRST = 2;
export const YEAR_COL_LAST = YEAR_COL_FIRST + YEARS - 1;
/** Returns: year 0 (closing) in B to year 10 in L. */
export const RETURNS_COL_FIRST = 2;
export const RETURNS_COL_LAST = RETURNS_COL_FIRST + YEARS;

/**
 * The cash flow lines, the same on Monthly CF and Annual CF: gross potential rent, vacancy,
 * recoveries, effective gross revenue, operating expenses, management fee, total operating
 * expenses, NOI, capital projects, reserves, cash flow before debt service, interest, principal
 * and cash flow after debt service.
 */
export type CashFlowLine =
  | 'gpr'
  | 'vac'
  | 'recov'
  | 'egr'
  | 'opex'
  | 'mgmt'
  | 'topex'
  | 'noi'
  | 'capex'
  | 'reserves'
  | 'cfbds'
  | 'interest'
  | 'principal'
  | 'cfads';

/** Rows of Monthly CF: the month number, its year from closing and its end date, then the lines. */
export const MONTHLY_ROW: Record<CashFlowLine | 'month' | 'year' | 'date', number> = {
  month: 3,
  year: 4,
  date: 5,
  gpr: 7,
  vac: 8,
  recov: 9,
  egr: 10,
  opex: 12,
  mgmt: 13,
  topex: 14,
  noi: 15,
  capex: 16,
  reserves: 17,
  cfbds: 18,
  interest: 19,
  principal: 20,
  cfads: 21,
};

/**
 * Rows of Annual CF: the year and its calendar year, the broker's growth schedule and the rent
 * index it compounds into (two rows that exist only with the schedule), the cash flow lines, then
 * debt service and the ratios (coverage, debt yield, cash-on-cash).
 */
export type AnnualRows = Record<
  CashFlowLine | 'year' | 'yearEnd' | 'sched' | 'index' | 'ds' | 'dscr' | 'dy' | 'coc',
  number
>;

function annualRows(cfg: BayviewConfig): AnnualRows {
  const shift = cfg.growth === 'schedule' ? 2 : 0;
  return {
    year: 3,
    yearEnd: 4,
    sched: 5,
    index: 6,
    gpr: 6 + shift,
    vac: 7 + shift,
    recov: 8 + shift,
    egr: 9 + shift,
    opex: 11 + shift,
    mgmt: 12 + shift,
    topex: 13 + shift,
    noi: 14 + shift,
    capex: 15 + shift,
    reserves: 16 + shift,
    cfbds: 17 + shift,
    interest: 18 + shift,
    principal: 19 + shift,
    cfads: 20 + shift,
    ds: 22 + shift,
    dscr: 23 + shift,
    dy: 24 + shift,
    coc: 25 + shift,
  };
}

/** Debt: a row per month from row 6, then a total row after a blank one. */
export const DEBT_ROW_FIRST = 6;
export const DEBT_ROW_LAST = DEBT_ROW_FIRST + MONTHS - 1;
export const DEBT_ROW_TOTAL = DEBT_ROW_LAST + 2;
/** The Debt columns other sheets read. */
export const DEBT_COL = { interest: 4, principal: 5, endingBalance: 7 };

/** Rows of Returns: the yearly cash flows, then the measures in column B. */
export const RETURNS_ROW = {
  year: 3,
  price: 4,
  cc: 5,
  loan: 6,
  cfbds: 7,
  ds: 8,
  sale: 9,
  selling: 10,
  repay: 11,
  unlev: 12,
  lev: 13,
  uirr: 15,
  lirr: 16,
  mult: 17,
  npv: 18,
  profit: 19,
  peak: 20,
};

/** Properties: a row per building under the header, then the portfolio total. */
export const PROPERTY_ROW_HEADER = 4;
export const PROPERTY_ROW_FIRST = 5;
export const PROPERTY_ROW_TOTAL = PROPERTY_ROW_FIRST + PROP_ORDER.length;

/** Lease Expirations: a row per calendar year from 2027, then the total. */
export const EXPIRY_ROW_FIRST = 5;
export const EXPIRY_ROW_LAST = EXPIRY_ROW_FIRST + YEARS - 1;
export const EXPIRY_ROW_TOTAL = EXPIRY_ROW_LAST + 1;

/** The Assumptions rows start under the title; values are in column B. */
export const ASSUMPTIONS_ROW_FIRST = 4;
const ASSUMPTIONS_VALUE_COL = 2;

/** Assumptions that are formulas rather than inputs: the loan, its payment, sources and uses. */
const COMPUTED_KEYS = [
  'loan',
  'pmt',
  'su_price',
  'su_cc',
  'su_uses',
  'su_loan',
  'su_equity',
  'su_sources',
  'su_check',
] as const;
export type ComputedKey = (typeof COMPUTED_KEYS)[number];
export type AssumptionKey = keyof Inputs | ComputedKey;

export function isComputed(key: AssumptionKey): key is ComputedKey {
  return (COMPUTED_KEYS as readonly string[]).includes(key);
}

export type AssumptionRow =
  | { kind: 'section'; title: string }
  | { kind: 'blank' }
  | { kind: 'value'; key: AssumptionKey; label: string; fmt: string; note?: string };

const BLANK: AssumptionRow = { kind: 'blank' };

function heading(title: string): AssumptionRow {
  return { kind: 'section', title };
}

function value(key: AssumptionKey, label: string, fmt: string, note?: string): AssumptionRow {
  return { kind: 'value', key, label, fmt, note };
}

function assumptionRows(cfg: BayviewConfig): AssumptionRow[] {
  const floatingRate =
    cfg.debt === 'floating'
      ? [
          value('sofr', 'SOFR (forward curve average)', PCT2, 'Chatham forward curve, 6 Nov'),
          value('spread', 'Spread over SOFR', PCT2),
          value('capStrike', 'SOFR cap strike', PCT2, '3-year cap purchased at closing'),
        ]
      : [];
  return [
    heading('Acquisition'),
    value('price', 'Purchase price', USD),
    value('closingCosts', 'Closing costs', PCT2, 'of purchase price'),
    value('closingDate', 'Closing date', DATE),
    value('hold', 'Hold period (years)', '0'),
    BLANK,
    heading('Financing'),
    value('ltv', 'Maximum loan-to-value', PCT1),
    value('loan', 'Loan amount', USD),
    value('rate', 'Interest rate (underwriting)', PCT2),
    ...floatingRate,
    value('amort', 'Amortization (years)', '0'),
    value('io', 'Interest-only period (months)', '0'),
    value('pmt', 'Monthly payment after interest-only', USD),
    value('targetDscr', 'Lender minimum DSCR (sizing)', MULT),
    value('targetDy', 'Lender minimum debt yield (sizing)', PCT1),
    BLANK,
    heading('Operations'),
    value('growth', 'Rent growth', PCT1, 'per year'),
    value('vacancy', 'Vacancy & credit loss', PCT1, 'of gross potential rent'),
    value('recoveries', 'Expense recoveries', PCT1, 'share of operating expenses billed back'),
    value('expGrowth', 'Expense growth', PCT1, 'per year'),
    value('mgmt', 'Management fee', PCT1, 'of effective gross revenue'),
    value('reserve', 'Capital reserve ($/SF)', USD2, 'per rentable SF per year'),
    BLANK,
    heading('Exit'),
    value('exitCap', 'Exit cap rate', PCT2),
    value('selling', 'Selling costs', PCT1, 'of gross sale price'),
    value('discount', 'Discount rate', PCT1, 'for NPV'),
    BLANK,
    heading('Sources & Uses'),
    value('su_price', 'Purchase price', USD),
    value('su_cc', 'Closing costs', USD),
    value('su_uses', 'Total uses', USD),
    value('su_loan', 'Senior loan', USD),
    value('su_equity', 'Sponsor equity', USD),
    value('su_sources', 'Total sources', USD),
    value('su_check', 'Sources less uses (check)', USD),
  ];
}

/** Numbers the columns of a table from A, in the order given. */
function numberColumns(keys: string[]): Record<string, number> {
  const cols: Record<string, number> = {};
  keys.forEach((key, i) => {
    cols[key] = i + 1;
  });
  return cols;
}

/** A sheet name as formulas write it: bare when it is a plain identifier, otherwise quoted. */
export function quoteSheet(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
}

/** `Sheet!$B$4`, or `Sheet!B4` when not absolute. */
export function cellRef(sheet: string, row: number, col: number, absolute = true): string {
  const fixed = absolute ? '$' : '';
  return `${quoteSheet(sheet)}!${fixed}${colToLetters(col)}${fixed}${row}`;
}

/** `Sheet!$B$4:$K$4` */
export function rangeRef(
  sheet: string,
  firstRow: number,
  firstCol: number,
  lastRow: number,
  lastCol: number,
): string {
  const from = `$${colToLetters(firstCol)}$${firstRow}`;
  return `${quoteSheet(sheet)}!${from}:$${colToLetters(lastCol)}$${lastRow}`;
}

export interface SheetNames {
  summary: string;
  assumptions: string;
  properties: string;
  rentRoll: string;
  expirations: string;
  tenantCredit: string;
  monthly: string;
  annual: string;
  debt: string;
  capex: string;
  sensitivity: string;
  returns: string;
  saleComps: string;
  lenderQuotes: string;
}

export class BayviewLayout {
  readonly sheets: SheetNames;
  readonly assumptionRows: AssumptionRow[];
  readonly propertyCols: Record<string, number>;
  readonly rentRollCols: Record<string, number>;
  /** the tenants in rent roll order: by building, then by suite */
  readonly tenants: Tenant[];
  /** the tenant rows and their total, then a by-building table two rows below */
  readonly rentRollRow: {
    header: number;
    first: number;
    last: number;
    total: number;
    byPropertyHeader: number;
    byPropertyFirst: number;
    byPropertyTotal: number;
  };
  readonly annualRow: AnnualRows;
  /** the project columns, then one column per year from `y1` */
  readonly capexCols: Record<string, number>;
  readonly capexRow: { header: number; first: number; last: number; total: number };
  readonly capexWidth: number;
  private readonly assumptionRowOf = new Map<AssumptionKey, number>();

  constructor(cfg: BayviewConfig) {
    this.sheets = {
      summary: 'Summary',
      assumptions: 'Assumptions',
      properties: 'Properties',
      rentRoll: 'Rent Roll',
      expirations: 'Lease Expirations',
      tenantCredit: 'Tenant Credit',
      monthly: 'Monthly CF',
      annual: 'Annual CF',
      debt: 'Debt',
      capex: cfg.sheets.capexName,
      sensitivity: cfg.sheets.sensName,
      returns: 'Returns',
      saleComps: 'Sale Comps',
      lenderQuotes: 'Lender Quotes',
    };

    this.assumptionRows = assumptionRows(cfg);
    this.assumptionRows.forEach((row, i) => {
      if (row.kind === 'value') this.assumptionRowOf.set(row.key, ASSUMPTIONS_ROW_FIRST + i);
    });

    this.propertyCols = numberColumns([
      'name',
      'code',
      'city',
      'built',
      ...(cfg.propertiesParking ? ['parking'] : []),
      'sf',
      'leased',
      'occ',
      'alloc',
      'price',
      'psf',
      'opex',
      'opexTotal',
    ]);

    this.rentRollCols = numberColumns([
      'tenant',
      ...(cfg.rentRoll.credit ? ['credit'] : []),
      'prop',
      'suite',
      ...(cfg.rentRoll.recovery ? ['recovery'] : []),
      'sf',
      'start',
      'end',
      'rent',
      'bump',
      'annual',
      'pct',
      'expYear',
      'remaining',
    ]);
    this.tenants = [...cfg.tenants];
    this.tenants.sort(
      (a, b) =>
        PROP_ORDER.indexOf(a.prop) - PROP_ORDER.indexOf(b.prop) || a.suite.localeCompare(b.suite),
    );
    const rentRollLast = 5 + this.tenants.length - 1;
    const byPropertyHeader = rentRollLast + 3;
    this.rentRollRow = {
      header: 4,
      first: 5,
      last: rentRollLast,
      total: rentRollLast + 1,
      byPropertyHeader,
      byPropertyFirst: byPropertyHeader + 1,
      byPropertyTotal: byPropertyHeader + 1 + PROP_ORDER.length,
    };

    this.annualRow = annualRows(cfg);

    const capexKeys = [
      'name',
      'prop',
      ...(cfg.capexCols.category ? ['category'] : []),
      ...(cfg.capexCols.status ? ['status'] : []),
      'year',
      'budget',
      'cont',
      'total',
    ];
    this.capexCols = numberColumns(capexKeys);
    this.capexCols.y1 = capexKeys.length + 1;
    this.capexWidth = this.capexCols.y1 + YEARS - 1;
    const capexLast = 6 + cfg.capex.length - 1;
    this.capexRow = { header: 5, first: 6, last: capexLast, total: capexLast + 1 };
  }

  assumptionRow(key: AssumptionKey): number {
    const row = this.assumptionRowOf.get(key);
    if (row === undefined) throw new Error(`No ${key} row on Assumptions in this version`);
    return row;
  }

  /** Absolute reference to a value on Assumptions, such as `Assumptions!$B$5`. */
  input(key: AssumptionKey): string {
    return cellRef(this.sheets.assumptions, this.assumptionRow(key), ASSUMPTIONS_VALUE_COL);
  }

  /** Absolute reference to one Rent Roll column over the tenant rows. */
  rentRollColumn(key: string): string {
    const col = this.rentRollCols[key];
    return rangeRef(this.sheets.rentRoll, this.rentRollRow.first, col, this.rentRollRow.last, col);
  }

  get propertySfTotal(): string {
    return cellRef(this.sheets.properties, PROPERTY_ROW_TOTAL, this.propertyCols.sf);
  }

  get propertyOpexTotal(): string {
    return cellRef(this.sheets.properties, PROPERTY_ROW_TOTAL, this.propertyCols.opexTotal);
  }

  get rentTotal(): string {
    return cellRef(this.sheets.rentRoll, this.rentRollRow.total, this.rentRollCols.annual);
  }

  get leasedSfTotal(): string {
    return cellRef(this.sheets.rentRoll, this.rentRollRow.total, this.rentRollCols.sf);
  }

  /** weighted average remaining lease term */
  get walt(): string {
    return cellRef(this.sheets.rentRoll, this.rentRollRow.total, this.rentRollCols.remaining);
  }

  get loanAtExit(): string {
    return cellRef(this.sheets.debt, DEBT_ROW_LAST, DEBT_COL.endingBalance);
  }

  get yearOneNoi(): string {
    return cellRef(this.sheets.annual, this.annualRow.noi, YEAR_COL_FIRST, false);
  }

  get yearTenNoi(): string {
    return cellRef(this.sheets.annual, this.annualRow.noi, YEAR_COL_LAST, false);
  }

  /** year-11 NOI: year 10 grown by a year of rent growth */
  get forwardNoi(): string {
    return `${this.yearTenNoi}*(1+${this.input('growth')})`;
  }
}
