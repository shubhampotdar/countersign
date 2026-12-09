/**
 * The tables of the Bayview model that an analyst types into: Assumptions, Properties, the Rent
 * Roll and the capital plan, and the sheets beside them (the lease expiration schedule and tenant
 * credit watchlist, which read the rent roll; the broker's sale comps and the lender quotes, which
 * nothing reads).
 */
import type ExcelJS from 'exceljs';
import { colToLetters, toA1 } from '../../../src/engine';
import {
  DATE,
  GREY_TEXT,
  NAVY,
  NUM,
  NUM1,
  PCT1,
  PCT2,
  USD,
  USD2,
  header,
  put,
  restyle,
  section,
  seededRandom,
  title,
  totalRow,
} from '../xl';
import { PROPERTIES, PROP_ORDER, type BayviewConfig } from './config';
import {
  ASSUMPTIONS_ROW_FIRST,
  EXPIRY_ROW_FIRST,
  EXPIRY_ROW_LAST,
  EXPIRY_ROW_TOTAL,
  PROPERTY_ROW_FIRST,
  PROPERTY_ROW_HEADER,
  PROPERTY_ROW_TOTAL,
  YEARS,
  isComputed,
  type AssumptionKey,
  type BayviewLayout,
  type ComputedKey,
} from './layout';

const YEAR_HEADING = '"Year "0';
/** Grey fill of the rent roll total in the investment-committee formatting. */
const IC_TOTAL_FILL = 'FFF3F4F6';

function computedAssumption(key: ComputedKey, cfg: BayviewConfig, layout: BayviewLayout): string {
  const valueOf = (other: AssumptionKey): string => `B${layout.assumptionRow(other)}`;
  switch (key) {
    case 'loan': {
      const ltvLoan = `${valueOf('price')}*${valueOf('ltv')}`;
      if (cfg.loanSizing === 'ltv') return `=${ltvLoan}`;
      if (cfg.loanSizing === 'dscr') {
        // the loan whose year-1 debt service the NOI covers at the lender's minimum DSCR
        const annualPaymentPerDollar = `(-PMT(${valueOf('rate')}/12,${valueOf('amort')}*12,1)*12)`;
        return `=MIN(${ltvLoan},${layout.yearOneNoi}/${valueOf('targetDscr')}/${annualPaymentPerDollar})`;
      }
      return `=MIN(${ltvLoan},${layout.yearOneNoi}/${valueOf('targetDy')})`;
    }
    case 'pmt':
      return `=-PMT(${valueOf('rate')}/12,${valueOf('amort')}*12,${valueOf('loan')})`;
    case 'su_price':
      return `=${valueOf('price')}`;
    case 'su_cc':
      return `=${valueOf('price')}*${valueOf('closingCosts')}`;
    case 'su_uses':
      return `=${valueOf('su_price')}+${valueOf('su_cc')}`;
    case 'su_loan':
      return `=${valueOf('loan')}`;
    case 'su_equity':
      return `=${valueOf('su_uses')}-${valueOf('su_loan')}`;
    case 'su_sources':
      return `=${valueOf('su_loan')}+${valueOf('su_equity')}`;
    case 'su_check':
      return `=${valueOf('su_sources')}-${valueOf('su_uses')}`;
  }
}

export function writeAssumptions(
  ws: ExcelJS.Worksheet,
  cfg: BayviewConfig,
  layout: BayviewLayout,
): void {
  ws.columns = [{ width: 38 }, { width: 16 }, { width: 40 }];
  title(ws, 'Bayview Medical Portfolio — Assumptions', 'USD · blue = input, black = formula');
  layout.assumptionRows.forEach((row, i) => {
    const r = ASSUMPTIONS_ROW_FIRST + i;
    if (row.kind === 'section') {
      section(ws, r, row.title, 3);
      return;
    }
    if (row.kind === 'blank') return;
    put(ws, r, 1, row.label);
    if (row.note) put(ws, r, 3, row.note, { color: GREY_TEXT });
    if (isComputed(row.key)) {
      put(ws, r, 2, computedAssumption(row.key, cfg, layout), { fmt: row.fmt });
    } else {
      put(ws, r, 2, cfg.inputs[row.key], { fmt: row.fmt, input: true });
    }
    if (row.key === 'su_uses' || row.key === 'su_sources') totalRow(ws, r, 2);
    if (row.key === 'su_check')
      ws.getCell(r, 1).font = { italic: true, color: { argb: GREY_TEXT } };
  });
}

const PROPERTY_HEADINGS: Record<string, string> = {
  name: 'Property',
  code: 'Code',
  city: 'City',
  built: 'Year built',
  parking: 'Parking spaces',
  sf: 'Rentable SF',
  leased: 'Leased SF',
  occ: 'Occupancy',
  alloc: 'Price allocation',
  price: 'Allocated price',
  psf: 'Price per SF',
  opex: 'Opex ($/SF)',
  opexTotal: 'Annual opex',
};
const PROPERTY_WIDTHS: Record<string, number> = { name: 30, city: 16 };

export function writeProperties(
  ws: ExcelJS.Worksheet,
  cfg: BayviewConfig,
  layout: BayviewLayout,
): void {
  const cols = layout.propertyCols;
  const at = (key: string, row: number): string => toA1(row, cols[key]);
  const keys = Object.keys(cols);
  ws.columns = keys.map((key) => ({ width: PROPERTY_WIDTHS[key] ?? 13 }));
  title(ws, 'Properties', 'Three medical office buildings acquired as one portfolio');
  header(
    ws,
    PROPERTY_ROW_HEADER,
    keys.map((key) => PROPERTY_HEADINGS[key]),
  );
  PROP_ORDER.forEach((code, i) => {
    const r = PROPERTY_ROW_FIRST + i;
    const building = PROPERTIES[code];
    put(ws, r, cols.name, building.name, { input: true });
    put(ws, r, cols.code, code, { input: true, align: 'right' });
    put(ws, r, cols.city, building.city, { input: true });
    put(ws, r, cols.built, building.built, { input: true, fmt: '0' });
    if (cfg.propertiesParking)
      put(ws, r, cols.parking, building.parking, { input: true, fmt: NUM });
    put(ws, r, cols.sf, building.sf, { input: true, fmt: NUM });
    const leased = `=SUMIF(${layout.rentRollColumn('prop')},${at('code', r)},${layout.rentRollColumn('sf')})`;
    put(ws, r, cols.leased, leased, { fmt: NUM });
    put(ws, r, cols.occ, `=${at('leased', r)}/${at('sf', r)}`, { fmt: PCT1 });
    put(ws, r, cols.alloc, building.alloc, { input: true, fmt: PCT1 });
    put(ws, r, cols.price, `=${layout.input('price')}*${at('alloc', r)}`, { fmt: USD });
    put(ws, r, cols.psf, `=${at('price', r)}/${at('sf', r)}`, { fmt: USD2 });
    put(ws, r, cols.opex, cfg.propertyOpex[code], { input: true, fmt: USD2 });
    put(ws, r, cols.opexTotal, `=${at('sf', r)}*${at('opex', r)}`, { fmt: USD });
  });

  const r = PROPERTY_ROW_TOTAL;
  const sumOf = (key: string): string =>
    `=SUM(${at(key, PROPERTY_ROW_FIRST)}:${at(key, PROPERTY_ROW_TOTAL - 1)})`;
  put(ws, r, 1, 'Portfolio');
  if (cfg.propertiesParking) put(ws, r, cols.parking, sumOf('parking'), { fmt: NUM });
  const totals: Array<[string, string]> = [
    ['sf', NUM],
    ['leased', NUM],
    ['alloc', PCT1],
    ['price', USD],
    ['opexTotal', USD],
  ];
  for (const [key, fmt] of totals) put(ws, r, cols[key], sumOf(key), { fmt });
  put(ws, r, cols.occ, `=${at('leased', r)}/${at('sf', r)}`, { fmt: PCT1 });
  put(ws, r, cols.psf, `=${at('price', r)}/${at('sf', r)}`, { fmt: USD2 });
  put(ws, r, cols.opex, `=${at('opexTotal', r)}/${at('sf', r)}`, { fmt: USD2 });
  totalRow(ws, r, keys.length);
}

const RENT_ROLL_HEADINGS: Record<string, string> = {
  tenant: 'Tenant',
  credit: 'Credit rating',
  prop: 'Property',
  suite: 'Suite',
  recovery: 'Recovery type',
  sf: 'Leased SF',
  start: 'Lease start',
  end: 'Lease end',
  rent: 'Rent ($/SF)',
  bump: 'Annual bumps',
  annual: 'Annual rent',
  pct: '% of rent',
  expYear: 'Expiry year',
  remaining: 'Remaining term (yrs)',
};
const RENT_ROLL_WIDTHS: Record<string, number> = {
  tenant: 32,
  recovery: 15,
  credit: 15,
  remaining: 13,
};
const DAYS_PER_YEAR = 365.25;

export function writeRentRoll(
  ws: ExcelJS.Worksheet,
  cfg: BayviewConfig,
  layout: BayviewLayout,
): void {
  const cols = layout.rentRollCols;
  const rows = layout.rentRollRow;
  const at = (key: string, row: number): string => toA1(row, cols[key]);
  /** column over the tenant rows, absolute, on this sheet */
  const tenantColumn = (key: string): string => {
    const letters = colToLetters(cols[key]);
    return `$${letters}$${rows.first}:$${letters}$${rows.last}`;
  };
  const rentTotal = `$${colToLetters(cols.annual)}$${rows.total}`;
  const keys = Object.keys(cols);
  const width = keys.length;

  ws.columns = keys.map((key) => ({ width: RENT_ROLL_WIDTHS[key] ?? 12 }));
  title(
    ws,
    'Rent Roll — Bayview Medical Portfolio',
    'In-place leases at closing · sorted by property and suite',
  );
  header(
    ws,
    rows.header,
    keys.map((key) => RENT_ROLL_HEADINGS[key]),
  );
  layout.tenants.forEach((tenant, i) => {
    const r = rows.first + i;
    put(ws, r, cols.tenant, tenant.name, { input: true });
    if (cfg.rentRoll.credit) put(ws, r, cols.credit, tenant.credit, { input: true });
    put(ws, r, cols.prop, tenant.prop, { input: true, align: 'right' });
    put(ws, r, cols.suite, tenant.suite, { input: true, align: 'right' });
    if (cfg.rentRoll.recovery) put(ws, r, cols.recovery, tenant.recovery, { input: true });
    put(ws, r, cols.sf, tenant.sf, { input: true, fmt: NUM });
    put(ws, r, cols.start, tenant.start, { input: true, fmt: DATE });
    put(ws, r, cols.end, tenant.end, { input: true, fmt: DATE });
    put(ws, r, cols.rent, tenant.rent, { input: true, fmt: USD2 });
    put(ws, r, cols.bump, tenant.bump, { input: true, fmt: PCT1 });
    put(ws, r, cols.annual, `=${at('sf', r)}*${at('rent', r)}`, { fmt: USD });
    put(ws, r, cols.pct, `=${at('annual', r)}/${rentTotal}`, { fmt: PCT1 });
    put(ws, r, cols.expYear, `=YEAR(${at('end', r)})`, { fmt: '0' });
    const yearsLeft = `=MAX(0,(${at('end', r)}-${layout.input('closingDate')})/${DAYS_PER_YEAR})`;
    put(ws, r, cols.remaining, yearsLeft, { fmt: NUM1 });
  });

  const total = rows.total;
  const tenantSum = (key: string): string => `=SUM(${at(key, rows.first)}:${at(key, rows.last)})`;
  put(ws, total, 1, 'Total / weighted average');
  put(ws, total, cols.sf, tenantSum('sf'), { fmt: NUM });
  put(ws, total, cols.rent, `=IFERROR(${at('annual', total)}/${at('sf', total)},0)`, {
    fmt: USD2,
  });
  put(ws, total, cols.annual, tenantSum('annual'), { fmt: USD });
  put(ws, total, cols.pct, tenantSum('pct'), { fmt: PCT1 });
  const remaining = `${at('remaining', rows.first)}:${at('remaining', rows.last)}`;
  const annual = `${at('annual', rows.first)}:${at('annual', rows.last)}`;
  put(ws, total, cols.remaining, `=SUMPRODUCT(${remaining},${annual})/${at('annual', total)}`, {
    fmt: NUM1,
  });
  totalRow(ws, total, width);
  if (cfg.icFormatting) restyle(ws, total, 1, total, width, { fill: IC_TOTAL_FILL });

  const subheading = { bold: true, color: NAVY };
  put(ws, rows.byPropertyHeader, 1, 'By property', subheading);
  put(ws, rows.byPropertyHeader, cols.sf, 'Leased SF', { ...subheading, align: 'right' });
  put(ws, rows.byPropertyHeader, cols.annual, 'Annual rent', { ...subheading, align: 'right' });
  put(ws, rows.byPropertyHeader, cols.pct, '% of rent', { ...subheading, align: 'right' });
  PROP_ORDER.forEach((code, i) => {
    const r = rows.byPropertyFirst + i;
    put(ws, r, 1, PROPERTIES[code].name);
    put(ws, r, cols.prop, code, { align: 'right' });
    const sumIfBuilding = (key: string): string =>
      `=SUMIF(${tenantColumn('prop')},${at('prop', r)},${tenantColumn(key)})`;
    put(ws, r, cols.sf, sumIfBuilding('sf'), { fmt: NUM });
    put(ws, r, cols.annual, sumIfBuilding('annual'), { fmt: USD });
    put(ws, r, cols.pct, `=${at('annual', r)}/${rentTotal}`, { fmt: PCT1 });
  });
  const portfolio = rows.byPropertyTotal;
  const buildingSum = (key: string): string =>
    `=SUM(${at(key, rows.byPropertyFirst)}:${at(key, portfolio - 1)})`;
  put(ws, portfolio, 1, 'Portfolio');
  put(ws, portfolio, cols.sf, buildingSum('sf'), { fmt: NUM });
  put(ws, portfolio, cols.annual, buildingSum('annual'), { fmt: USD });
  put(ws, portfolio, cols.pct, buildingSum('pct'), { fmt: PCT1 });
  totalRow(ws, portfolio, width);
}

/** The first calendar year of the expiration schedule: the year of closing. */
const FIRST_EXPIRY_YEAR = 2027;

export function writeLeaseExpirations(ws: ExcelJS.Worksheet, layout: BayviewLayout): void {
  ws.columns = [
    { width: 12 },
    { width: 14 },
    { width: 14 },
    { width: 12 },
    { width: 16 },
    { width: 12 },
    { width: 14 },
  ];
  title(ws, 'Lease Expiration Schedule', 'Leases expiring by calendar year, from the rent roll');
  header(ws, 4, [
    'Year',
    'Leases',
    'SF expiring',
    '% of SF',
    'Rent expiring',
    '% of rent',
    'Cumulative %',
  ]);
  const expiryYears = layout.rentRollColumn('expYear');
  for (let i = 0; i < YEARS; i++) {
    const r = EXPIRY_ROW_FIRST + i;
    put(ws, r, 1, FIRST_EXPIRY_YEAR + i, { fmt: '0', input: true });
    put(ws, r, 2, `=COUNTIF(${expiryYears},A${r})`, { fmt: '0' });
    put(ws, r, 3, `=SUMIF(${expiryYears},A${r},${layout.rentRollColumn('sf')})`, { fmt: NUM });
    put(ws, r, 4, `=C${r}/${layout.leasedSfTotal}`, { fmt: PCT1 });
    put(ws, r, 5, `=SUMIF(${expiryYears},A${r},${layout.rentRollColumn('annual')})`, {
      fmt: USD,
    });
    put(ws, r, 6, `=E${r}/${layout.rentTotal}`, { fmt: PCT1 });
    put(ws, r, 7, i === 0 ? `=F${r}` : `=G${r - 1}+F${r}`, { fmt: PCT1 });
  }
  const total = EXPIRY_ROW_TOTAL;
  put(ws, total, 1, 'Total');
  for (const col of [2, 3, 5]) {
    const letters = colToLetters(col);
    put(ws, total, col, `=SUM(${letters}${EXPIRY_ROW_FIRST}:${letters}${EXPIRY_ROW_LAST})`, {
      fmt: col === 5 ? USD : NUM,
    });
  }
  put(ws, total, 4, `=C${total}/${layout.leasedSfTotal}`, { fmt: PCT1 });
  put(ws, total, 6, `=E${total}/${layout.rentTotal}`, { fmt: PCT1 });
  totalRow(ws, total, 7);
}

/** The watchlist: the largest tenants by rent. */
const WATCHLIST_SIZE = 8;
/** A tenant paying more than this share of the rent is flagged for the lender. */
const CONCENTRATION_LIMIT = 0.05;

export function writeTenantCredit(ws: ExcelJS.Worksheet, layout: BayviewLayout): void {
  ws.columns = [{ width: 32 }, { width: 16 }, { width: 16 }, { width: 12 }, { width: 14 }];
  title(ws, 'Tenant Credit Watchlist', 'Largest tenants and those flagged by the lender');
  header(ws, 4, ['Tenant', 'Rating', 'Annual rent', '% of rent', 'Flag']);
  const byRent = [...layout.tenants];
  byRent.sort((a, b) => b.sf * b.rent - a.sf * a.rent);
  byRent.slice(0, WATCHLIST_SIZE).forEach((tenant, i) => {
    const r = 5 + i;
    put(ws, r, 1, tenant.name, { input: true });
    put(ws, r, 2, tenant.credit, { input: true });
    const rent = `=SUMIF(${layout.rentRollColumn('tenant')},A${r},${layout.rentRollColumn('annual')})`;
    put(ws, r, 3, rent, { fmt: USD });
    put(ws, r, 4, `=C${r}/${layout.rentTotal}`, { fmt: PCT1 });
    put(ws, r, 5, `=IF(OR(B${r}="Not rated",D${r}>${CONCENTRATION_LIMIT}),"Watch","OK")`);
  });
  put(ws, 14, 1, 'Watchlist share of rent');
  put(ws, 14, 4, '=SUM(D5:D12)', { fmt: PCT1, bold: true });
}

const CAPEX_HEADINGS: Record<string, string> = {
  name: 'Project',
  prop: 'Property',
  category: 'Category',
  status: 'Status',
  year: 'Year',
  budget: 'Budget',
  cont: 'Contingency',
  total: 'Total',
};

/** The project name is widest, the other text columns medium, the numbers narrow. */
function capexColumnWidth(col: number, yearCol: number): number {
  if (col === 1) return 30;
  if (col < yearCol) return 16;
  return 12;
}

export function writeCapitalPlan(
  ws: ExcelJS.Worksheet,
  cfg: BayviewConfig,
  layout: BayviewLayout,
): void {
  const cols = layout.capexCols;
  const rows = layout.capexRow;
  const letters = (key: string): string => colToLetters(cols[key]);
  ws.columns = Array.from({ length: layout.capexWidth }, (_, i) => ({
    width: capexColumnWidth(i + 1, cols.year),
  }));
  title(
    ws,
    layout.sheets.capex === 'Capex' ? 'Capital Expenditures' : 'Capital Plan',
    'Projects by year from closing, including contingency',
  );
  const projectKeys = Object.keys(cols).filter((key) => key !== 'y1');
  header(
    ws,
    rows.header,
    projectKeys.map((key) => CAPEX_HEADINGS[key]),
  );
  const yearNumbers = Array.from({ length: YEARS }, (_, i) => i + 1);
  header(ws, rows.header, yearNumbers, cols.y1, YEAR_HEADING);
  cfg.capex.forEach((project, i) => {
    const r = rows.first + i;
    put(ws, r, cols.name, project.name, { input: true });
    put(ws, r, cols.prop, project.prop, { input: true, align: 'right' });
    if (cfg.capexCols.category) put(ws, r, cols.category, project.category, { input: true });
    if (cfg.capexCols.status) put(ws, r, cols.status, project.status, { input: true });
    put(ws, r, cols.year, project.year, { input: true, fmt: '0' });
    put(ws, r, cols.budget, project.budget, { input: true, fmt: USD });
    put(ws, r, cols.cont, project.contingency, { input: true, fmt: PCT1 });
    put(ws, r, cols.total, `=${letters('budget')}${r}*(1+${letters('cont')}${r})`, { fmt: USD });
    // the project's total lands in the year column whose heading matches its year
    for (let year = 0; year < YEARS; year++) {
      const col = cols.y1 + year;
      const inYear = `=IF($${letters('year')}${r}=${colToLetters(col)}$${rows.header},$${letters('total')}${r},0)`;
      put(ws, r, col, inYear, { fmt: USD });
    }
  });
  put(ws, rows.total, 1, 'Total capital projects');
  const yearCols = yearNumbers.map((year) => cols.y1 + year - 1);
  for (const col of [cols.budget, cols.total, ...yearCols]) {
    const column = colToLetters(col);
    put(ws, rows.total, col, `=SUM(${column}${rows.first}:${column}${rows.last})`, { fmt: USD });
  }
  totalRow(ws, rows.total, layout.capexWidth);
}

const COMP_CITIES = [
  'San Francisco',
  'Oakland',
  'San Mateo',
  'Walnut Creek',
  'Roseville',
  'Sacramento',
  'San Jose',
  'Palo Alto',
];
const COMP_NAMES = [
  'Mission Medical Plaza',
  'Lakeshore Health Center',
  'Peninsula MOB',
  'Ygnacio Medical Arts',
  'Eureka Medical Office',
  'Capitol Health Pavilion',
  'Willow Glen Medical',
  'Stanford Ave MOB',
  'Bayshore Clinic Building',
  'Diablo Valley Medical',
  'Hillsdale Medical Center',
  'Natomas Health Plaza',
];
/** Seed for the comps' sizes, prices and cap rates. */
const COMPS_SEED = 77;

export function writeSaleComps(ws: ExcelJS.Worksheet): void {
  ws.columns = [
    { width: 30 },
    { width: 16 },
    { width: 10 },
    { width: 12 },
    { width: 14 },
    { width: 12 },
    { width: 10 },
  ];
  title(ws, 'Sale Comparables', 'From the broker’s offering memorandum, September 2026');
  header(ws, 4, ['Property', 'City', 'Sold', 'SF', 'Price', 'Price/SF', 'Cap rate']);
  const random = seededRandom(COMPS_SEED);
  COMP_NAMES.forEach((name, i) => {
    const r = 5 + i;
    // 30,000 to 90,000 SF at $380 to $600 per SF, sold 2024 to 2026 at a 5.5% to 7.5% cap rate
    const sf = Math.round((30000 + random() * 60000) / 100) * 100;
    const pricePerSf = 380 + random() * 220;
    put(ws, r, 1, name, { input: true });
    put(ws, r, 2, COMP_CITIES[i % COMP_CITIES.length], { input: true });
    put(ws, r, 3, 2024 + Math.floor(random() * 3), { input: true, fmt: '0' });
    put(ws, r, 4, sf, { input: true, fmt: NUM });
    put(ws, r, 5, Math.round((sf * pricePerSf) / 10000) * 10000, { input: true, fmt: USD });
    put(ws, r, 6, `=E${r}/D${r}`, { fmt: USD2 });
    put(ws, r, 7, Math.round((0.055 + random() * 0.02) * 10000) / 10000, {
      input: true,
      fmt: PCT2,
    });
  });
  put(ws, 18, 1, 'Average');
  put(ws, 18, 6, '=AVERAGE(F5:F16)', { fmt: USD2 });
  put(ws, 18, 7, '=AVERAGE(G5:G16)', { fmt: PCT2 });
  put(ws, 19, 1, 'Median');
  put(ws, 19, 6, '=MEDIAN(F5:F16)', { fmt: USD2 });
  put(ws, 19, 7, '=MEDIAN(G5:G16)', { fmt: PCT2 });
  totalRow(ws, 18, 7);
}

/** lender, rate, LTV, term in years, fee */
const LENDER_QUOTES: Array<[string, number, number, number, number]> = [
  ['Bank of the West', 0.0605, 0.6, 5, 0.0075],
  ['Pacific Western', 0.0595, 0.6, 7, 0.01],
  ['Mesa Life Insurance', 0.0585, 0.55, 10, 0.005],
  ['Golden State CMBS', 0.0625, 0.65, 10, 0.01],
  ['Harbor Credit Fund', 0.0725, 0.7, 3, 0.0125],
];

export function writeLenderQuotes(ws: ExcelJS.Worksheet): void {
  ws.columns = [
    { width: 26 },
    { width: 12 },
    { width: 10 },
    { width: 10 },
    { width: 10 },
    { width: 12 },
  ];
  title(ws, 'Lender Quotes', 'Indicative terms received in October 2026');
  header(ws, 4, ['Lender', 'Rate', 'LTV', 'Term', 'Fee', 'All-in rate']);
  LENDER_QUOTES.forEach(([lender, rate, ltv, term, fee], i) => {
    const r = 5 + i;
    put(ws, r, 1, lender, { input: true });
    put(ws, r, 2, rate, { input: true, fmt: PCT2 });
    put(ws, r, 3, ltv, { input: true, fmt: PCT1 });
    put(ws, r, 4, term, { input: true, fmt: '0' });
    put(ws, r, 5, fee, { input: true, fmt: PCT2 });
    // the fee spread over the term
    put(ws, r, 6, `=B${r}+E${r}/D${r}`, { fmt: PCT2 });
  });
}
