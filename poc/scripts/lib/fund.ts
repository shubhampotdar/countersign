/**
 * "Fund II — 2026 Operating Budget vs Actuals": a mid-size asset-management
 * workbook of a different shape from the deal models (monthly budget and
 * actuals by GL line, a variance sheet, and a by-property roll-up).
 */
import ExcelJS from 'exceljs';
import { colToLetters, toA1 } from '../../src/engine';
import {
  GREY_TEXT,
  NAVY,
  NUM,
  PCT1,
  USD,
  calculatedXlsx,
  header,
  put,
  section,
  seededRandom,
  title,
  totalRow,
  utcDate,
  type CellInput,
} from './xl';

export interface FundProperty {
  name: string;
  market: string;
  sf: number;
  budgetNoi: number;
  /** actual NOI run-rate relative to budget (1.02 = 2% ahead) */
  drift: number;
  priorYear: number;
  /** a sheet the budget NOI is read from, instead of being typed in */
  linkedSheet?: string;
}

export interface FundConfig {
  /** months of actuals booked (10 = through October) */
  actualMonths: number;
  properties: FundProperty[];
  /** the full-year forecast is actuals plus the remaining budget, or the actuals' run-rate */
  forecast: 'budget' | 'runRate';
  /** optional By Property columns */
  cols: { priorYear: boolean; q4Forecast: boolean };
  /** the Lakeside Plaza acquisition sheet */
  acquisitionSheet: boolean;
}

const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

/** A GL line: revenue, operating expense or capital, with its annual budget. */
interface Line {
  key: string;
  label: string;
  kind: 'rev' | 'exp' | 'cap';
  annual: number;
}

const LINES: Line[] = [
  { key: 'rent', label: 'Base rent', kind: 'rev', annual: 23800000 },
  { key: 'recov', label: 'Expense recoveries', kind: 'rev', annual: 5100000 },
  { key: 'parking', label: 'Parking income', kind: 'rev', annual: 1250000 },
  { key: 'other', label: 'Other income', kind: 'rev', annual: 310000 },
  { key: 'rm', label: 'Repairs & maintenance', kind: 'exp', annual: 1480000 },
  { key: 'jan', label: 'Janitorial', kind: 'exp', annual: 920000 },
  { key: 'util', label: 'Utilities', kind: 'exp', annual: 1650000 },
  { key: 'sec', label: 'Security', kind: 'exp', annual: 540000 },
  { key: 'ins', label: 'Insurance', kind: 'exp', annual: 780000 },
  { key: 'tax', label: 'Property taxes', kind: 'exp', annual: 2950000 },
  { key: 'mgmt', label: 'Management fees', kind: 'exp', annual: 720000 },
  { key: 'admin', label: 'Administrative', kind: 'exp', annual: 365000 },
  { key: 'lc', label: 'Leasing commissions', kind: 'cap', annual: 640000 },
  { key: 'ti', label: 'Tenant improvements', kind: 'cap', annual: 1900000 },
  { key: 'bi', label: 'Building improvements', kind: 'cap', annual: 1150000 },
];
/** Monthly weights of the annual budget: the summer months run higher (utilities, parking). */
const SEASON = [0.98, 0.97, 1.0, 1.0, 1.01, 1.03, 1.06, 1.07, 1.02, 0.99, 0.94, 0.93];

/** name, market, rentable SF */
const PORTFOLIO: Array<[string, string, number]> = [
  ['Oakland Tech Center', 'Oakland', 186000],
  ['Peninsula Corporate Park', 'San Mateo', 142000],
  ['Diablo Business Center', 'Walnut Creek', 98000],
  ['Capitol Mall Tower', 'Sacramento', 224000],
  ['Stevens Creek Offices', 'San Jose', 118000],
  ['Emeryville Labs', 'Emeryville', 76000],
  ['Natomas Gateway', 'Sacramento', 132000],
  ['Mission Valley Plaza', 'San Diego', 104000],
];
const PORTFOLIO_SEED = 2027;

function fundProperties(): FundProperty[] {
  const random = seededRandom(PORTFOLIO_SEED);
  return PORTFOLIO.map(([name, market, sf]) => {
    // $14 to $24 of NOI per SF, to the nearest thousand dollars
    const budgetNoi = Math.round((sf * (14 + random() * 10)) / 1000) * 1000;
    return {
      name,
      market,
      sf,
      budgetNoi,
      // 93% to 105% of budget
      drift: Math.round((0.93 + random() * 0.12) * 1000) / 1000,
      // 90% to 98% of this year's budget
      priorYear: Math.round((budgetNoi * (0.9 + random() * 0.08)) / 1000) * 1000,
    };
  });
}

/** The workbook with actuals through August. */
export function baseFundConfig(): FundConfig {
  return {
    actualMonths: 8,
    properties: fundProperties(),
    forecast: 'budget',
    cols: { priorYear: true, q4Forecast: false },
    acquisitionSheet: false,
  };
}

/** A copy that a scenario can change without touching the version it started from. */
export function cloneFund(config: FundConfig): FundConfig {
  return {
    ...config,
    properties: config.properties.map((property) => ({ ...property })),
    cols: { ...config.cols },
  };
}

/** The budget for a GL line in a month (0-based), to the nearest hundred dollars. */
function budgetFor(line: Line, month: number): number {
  return Math.round(((line.annual / 12) * SEASON[month]) / 100) * 100;
}

/** The booked actual for a GL line in a month: the budget, off by a deterministic amount. */
function actualFor(line: Line, month: number): number {
  const random = seededRandom(line.key.length * 1000 + month * 37 + (line.annual % 997));
  // revenue lands within a few percent, expenses vary more, capital spend is lumpy
  let drift: number;
  if (line.kind === 'rev') drift = 0.97 + random() * 0.05;
  else if (line.kind === 'exp') drift = 0.94 + random() * 0.14;
  else drift = 0.6 + random() * 0.8;
  return Math.round((budgetFor(line, month) * drift) / 100) * 100;
}

type Total = 'rev' | 'exp' | 'cap' | 'noi' | 'cf';

/** The rows shared by Budget, Actuals and Variance. */
type GlRow =
  | { kind: 'section'; title: string }
  | { kind: 'blank' }
  | { kind: 'line'; line: Line }
  | { kind: 'total'; total: Total; label: string };

const linesOf = (kind: Line['kind']): GlRow[] =>
  LINES.filter((line) => line.kind === kind).map((line) => ({ kind: 'line', line }));

const GL_ROWS: GlRow[] = [
  { kind: 'section', title: 'Revenue' },
  ...linesOf('rev'),
  { kind: 'total', total: 'rev', label: 'Total revenue' },
  { kind: 'blank' },
  { kind: 'section', title: 'Operating expenses' },
  ...linesOf('exp'),
  { kind: 'total', total: 'exp', label: 'Total operating expenses' },
  { kind: 'blank' },
  { kind: 'total', total: 'noi', label: 'Net operating income' },
  { kind: 'blank' },
  { kind: 'section', title: 'Capital' },
  ...linesOf('cap'),
  { kind: 'total', total: 'cap', label: 'Total capital' },
  { kind: 'blank' },
  { kind: 'total', total: 'cf', label: 'Cash flow after capital' },
];
const GL_ROW_FIRST = 5;

function glRow(matches: (row: GlRow) => boolean): number {
  const index = GL_ROWS.findIndex(matches);
  if (index < 0) throw new Error('No such GL row');
  return GL_ROW_FIRST + index;
}

function rowOfTotal(total: Total): number {
  return glRow((row) => row.kind === 'total' && row.total === total);
}

/** The first and last rows of the GL lines of one kind, which its total sums. */
function linesSpan(kind: Line['kind']): [number, number] {
  const rows = LINES.filter((line) => line.kind === kind).map((line) =>
    glRow((row) => row.kind === 'line' && row.line === line),
  );
  return [Math.min(...rows), Math.max(...rows)];
}

function totalFormula(total: Total, col: string): string {
  if (total === 'noi') return `=${col}${rowOfTotal('rev')}-${col}${rowOfTotal('exp')}`;
  if (total === 'cf') return `=${col}${rowOfTotal('noi')}-${col}${rowOfTotal('cap')}`;
  const [first, last] = linesSpan(total);
  return `=SUM(${col}${first}:${col}${last})`;
}

/** Column N: full year on Budget, year to date on Actuals and Variance. */
const TOTAL_COL = 14;
/** Months of actuals, typed on the summary; Variance and By Property read it. */
const ACTUAL_MONTHS = 'Summary!$B$5';

function monthNumbersRow(ws: ExcelJS.Worksheet): void {
  put(ws, 3, 1, 'Month', { color: GREY_TEXT });
  MONTHS.forEach((_, i) =>
    put(ws, 3, 2 + i, i + 1, { color: GREY_TEXT, fmt: '0', align: 'right' }),
  );
}

/** A GL sheet (Budget or Actuals): one column per month, totals per section and the year. */
function writeGl(
  ws: ExcelJS.Worksheet,
  heading: string,
  subtitle: string,
  amount: (line: Line, month: number) => CellInput,
  totalLabel: string,
): void {
  ws.columns = [{ width: 30 }, ...MONTHS.map(() => ({ width: 12 })), { width: 14 }];
  title(ws, heading, subtitle);
  monthNumbersRow(ws);
  header(ws, 4, ['GL line', ...MONTHS, totalLabel]);
  GL_ROWS.forEach((row, i) => {
    const r = GL_ROW_FIRST + i;
    if (row.kind === 'section') {
      section(ws, r, row.title, TOTAL_COL);
      return;
    }
    if (row.kind === 'blank') return;
    put(ws, r, 1, row.kind === 'line' ? row.line.label : row.label);
    for (let month = 0; month < 12; month++) {
      const col = 2 + month;
      const value =
        row.kind === 'line' ? amount(row.line, month) : totalFormula(row.total, colToLetters(col));
      if (value !== null) put(ws, r, col, value, { fmt: USD, input: row.kind === 'line' });
    }
    put(ws, r, TOTAL_COL, `=SUM(B${r}:M${r})`, { fmt: USD });
    if (row.kind === 'total') totalRow(ws, r, TOTAL_COL);
  });
}

function writeVariance(ws: ExcelJS.Worksheet): void {
  ws.columns = [
    { width: 30 },
    ...MONTHS.map(() => ({ width: 12 })),
    { width: 14 },
    { width: 14 },
    { width: 10 },
  ];
  title(
    ws,
    'Variance — Actual less Budget',
    'Favourable revenue and unfavourable expense variances are positive and negative respectively',
  );
  monthNumbersRow(ws);
  header(ws, 4, ['GL line', ...MONTHS, 'YTD variance', 'YTD budget', 'YTD %']);
  GL_ROWS.forEach((row, i) => {
    const r = GL_ROW_FIRST + i;
    if (row.kind === 'section') {
      section(ws, r, row.title, 16);
      return;
    }
    if (row.kind === 'blank') return;
    put(ws, r, 1, row.kind === 'line' ? row.line.label : row.label);
    for (let month = 0; month < 12; month++) {
      const col = colToLetters(2 + month);
      // blank for months without actuals yet
      const variance = `=IF(${col}$3>${ACTUAL_MONTHS},"",Actuals!${col}${r}-Budget!${col}${r})`;
      put(ws, r, 2 + month, variance, { fmt: USD });
    }
    put(ws, r, 14, `=SUM(B${r}:M${r})`, { fmt: USD });
    put(ws, r, 15, `=SUMIF(Budget!$B$3:$M$3,"<="&${ACTUAL_MONTHS},Budget!B${r}:M${r})`, {
      fmt: USD,
    });
    put(ws, r, 16, `=IFERROR(N${r}/O${r},0)`, { fmt: PCT1 });
    if (row.kind === 'total') totalRow(ws, r, 16);
  });
}

const BY_PROPERTY_HEADINGS: Record<string, string> = {
  name: 'Property',
  market: 'Market',
  sf: 'Rentable SF',
  budget: 'FY budget NOI',
  ytdBudget: 'YTD budget',
  ytdActual: 'YTD actual',
  variance: 'Variance',
  varPct: 'Variance %',
  forecast: 'FY forecast',
  q4: 'Q4 forecast',
  prior: 'Prior-year NOI',
  noiPsf: 'Forecast NOI/SF',
};
const BY_PROPERTY_ROW_FIRST = 5;
const NOI_PER_SF = '"$"#,##0.00';

/** The By Property table's columns and rows, which the summary also reads. */
function byPropertyLayout(cfg: FundConfig): {
  keys: string[];
  at: (key: string, row: number) => string;
  col: Record<string, number>;
  lastRow: number;
  totalRow: number;
} {
  const keys = [
    'name',
    'market',
    'sf',
    'budget',
    'ytdBudget',
    'ytdActual',
    'variance',
    'varPct',
    'forecast',
    ...(cfg.cols.q4Forecast ? ['q4'] : []),
    ...(cfg.cols.priorYear ? ['prior'] : []),
    'noiPsf',
  ];
  const col: Record<string, number> = {};
  keys.forEach((key, i) => {
    col[key] = i + 1;
  });
  const lastRow = BY_PROPERTY_ROW_FIRST + cfg.properties.length - 1;
  return {
    keys,
    col,
    at: (key, row) => toA1(row, col[key]),
    lastRow,
    totalRow: lastRow + 1,
  };
}

function writeByProperty(ws: ExcelJS.Worksheet, cfg: FundConfig): void {
  const { keys, col, at, lastRow, totalRow: total } = byPropertyLayout(cfg);
  ws.columns = keys.map((key) => ({ width: key === 'name' ? 28 : 14 }));
  title(ws, 'NOI by Property', 'Full-year budget, year to date and forecast');
  header(
    ws,
    4,
    keys.map((key) => BY_PROPERTY_HEADINGS[key]),
  );
  cfg.properties.forEach((property, i) => {
    const r = BY_PROPERTY_ROW_FIRST + i;
    put(ws, r, col.name, property.name, { input: true });
    put(ws, r, col.market, property.market, { input: true });
    put(ws, r, col.sf, property.sf, { input: true, fmt: NUM });
    // a property bought this year reads its stub-period budget from its own sheet
    const budget = property.linkedSheet ? `='${property.linkedSheet}'!$B$11` : property.budgetNoi;
    put(ws, r, col.budget, budget, { input: !property.linkedSheet, fmt: USD });
    put(ws, r, col.ytdBudget, `=${at('budget', r)}*${ACTUAL_MONTHS}/12`, { fmt: USD });
    const ytdActual = (property.budgetNoi * cfg.actualMonths) / 12;
    put(ws, r, col.ytdActual, Math.round((ytdActual * property.drift) / 1000) * 1000, {
      input: true,
      fmt: USD,
    });
    put(ws, r, col.variance, `=${at('ytdActual', r)}-${at('ytdBudget', r)}`, { fmt: USD });
    put(ws, r, col.varPct, `=IFERROR(${at('variance', r)}/${at('ytdBudget', r)},0)`, {
      fmt: PCT1,
    });
    const forecast =
      cfg.forecast === 'budget'
        ? `=${at('ytdActual', r)}+${at('budget', r)}*(12-${ACTUAL_MONTHS})/12`
        : `=${at('ytdActual', r)}/${ACTUAL_MONTHS}*12`;
    put(ws, r, col.forecast, forecast, { fmt: USD });
    if (cfg.cols.q4Forecast) {
      put(ws, r, col.q4, `=${at('forecast', r)}-${at('ytdActual', r)}`, { fmt: USD });
    }
    if (cfg.cols.priorYear) put(ws, r, col.prior, property.priorYear, { input: true, fmt: USD });
    put(ws, r, col.noiPsf, `=${at('forecast', r)}/${at('sf', r)}`, { fmt: NOI_PER_SF });
  });
  put(ws, total, 1, 'Fund II total');
  const summed = [
    'sf',
    'budget',
    'ytdBudget',
    'ytdActual',
    'variance',
    'forecast',
    ...(cfg.cols.q4Forecast ? ['q4'] : []),
    ...(cfg.cols.priorYear ? ['prior'] : []),
  ];
  for (const key of summed) {
    put(ws, total, col[key], `=SUM(${at(key, BY_PROPERTY_ROW_FIRST)}:${at(key, lastRow)})`, {
      fmt: key === 'sf' ? NUM : USD,
    });
  }
  put(ws, total, col.varPct, `=IFERROR(${at('variance', total)}/${at('ytdBudget', total)},0)`, {
    fmt: PCT1,
  });
  put(ws, total, col.noiPsf, `=${at('forecast', total)}/${at('sf', total)}`, { fmt: NOI_PER_SF });
  totalRow(ws, total, keys.length);
}

function writeAcquisition(ws: ExcelJS.Worksheet): void {
  ws.columns = [{ width: 34 }, { width: 16 }, { width: 30 }];
  title(
    ws,
    'Lakeside Plaza — Acquisition Budget',
    'Closed 15 October 2026 · stub-period budget through December',
  );
  // rows 5 to 12; the formulas refer to the rows above them
  const items: Array<[string, CellInput, string]> = [
    ['Purchase price', 41250000, USD],
    ['Closing date', utcDate(2026, 10, 15), 'mmm d, yyyy'],
    ['Rentable SF', 96000, NUM],
    ['In-place NOI (annual)', 2640000, USD],
    ['Going-in cap rate', '=B8/B5', PCT1],
    ['Months owned in 2026', 2.5, '0.0'],
    ['2026 NOI (stub period)', '=B8/12*B10', USD],
    ['NOI per SF', '=B11/B7', NOI_PER_SF],
  ];
  items.forEach(([label, value, fmt], i) => {
    put(ws, 5 + i, 1, label);
    put(ws, 5 + i, 2, value, { fmt, input: typeof value !== 'string' });
  });
}

function writeSummary(ws: ExcelJS.Worksheet, cfg: FundConfig): void {
  const byProperty = byPropertyLayout(cfg);
  const forecastTotal = `'By Property'!${byProperty.at('forecast', byProperty.totalRow)}`;
  const budgetTotal = `'By Property'!${byProperty.at('budget', byProperty.totalRow)}`;
  ws.columns = [{ width: 36 }, { width: 18 }, { width: 40 }];
  title(ws, 'Fund II — 2026 Budget vs Actuals', 'Portfolio summary for the quarterly board pack');
  put(ws, 4, 1, 'Reporting', { bold: true, color: NAVY });
  put(ws, 5, 1, 'Months of actuals');
  put(ws, 5, 2, cfg.actualMonths, { input: true, fmt: '0' });
  put(ws, 5, 3, `through ${MONTHS[cfg.actualMonths - 1]} 2026`, { color: GREY_TEXT });
  const measures: Array<[string, string, string]> = [
    ['YTD revenue', `=Actuals!N${rowOfTotal('rev')}`, USD],
    ['YTD revenue vs budget', `=Variance!P${rowOfTotal('rev')}`, PCT1],
    ['YTD operating expenses', `=Actuals!N${rowOfTotal('exp')}`, USD],
    ['YTD expenses vs budget', `=Variance!P${rowOfTotal('exp')}`, PCT1],
    ['YTD NOI', `=Actuals!N${rowOfTotal('noi')}`, USD],
    ['YTD NOI vs budget', `=Variance!P${rowOfTotal('noi')}`, PCT1],
    ['Full-year NOI budget', `=Budget!N${rowOfTotal('noi')}`, USD],
    ['Full-year NOI forecast (by property)', `=${forecastTotal}`, USD],
    ['Forecast vs budget', `=${forecastTotal}/${budgetTotal}-1`, PCT1],
    ['YTD capital spend', `=Actuals!N${rowOfTotal('cap')}`, USD],
    ['Properties', `=COUNTA('By Property'!A${BY_PROPERTY_ROW_FIRST}:A${byProperty.lastRow})`, '0'],
  ];
  put(ws, 7, 1, 'Portfolio', { bold: true, color: NAVY });
  measures.forEach(([label, formula, fmt], i) => {
    put(ws, 8 + i, 1, label);
    put(ws, 8 + i, 2, formula, { fmt });
  });
}

/** The header rows and the GL line names stay in view while scrolling. */
function frozenGl(): Partial<ExcelJS.AddWorksheetOptions> {
  return { views: [{ state: 'frozen', xSplit: 1, ySplit: 4 }] };
}

export async function buildFund(cfg: FundConfig): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Harbor Way Partners';
  wb.created = new Date('2026-01-12T09:00:00Z');
  const summary = wb.addWorksheet('Summary');
  const budget = wb.addWorksheet('Budget', frozenGl());
  const actuals = wb.addWorksheet('Actuals', frozenGl());
  const variance = wb.addWorksheet('Variance', frozenGl());
  const byProperty = wb.addWorksheet('By Property', { views: [{ state: 'frozen', ySplit: 4 }] });
  const acquisition = cfg.acquisitionSheet ? wb.addWorksheet('Lakeside Plaza') : null;

  writeGl(
    budget,
    'Fund II — 2026 Operating Budget',
    'Portfolio total, eight office properties · approved by the board in December 2025',
    budgetFor,
    'Full year',
  );
  writeGl(
    actuals,
    'Fund II — 2026 Actuals',
    `Booked through ${MONTHS[cfg.actualMonths - 1]} · from the property managers’ monthly reports`,
    (line, month) => (month < cfg.actualMonths ? actualFor(line, month) : null),
    'Year to date',
  );
  writeVariance(variance);
  writeByProperty(byProperty, cfg);
  if (acquisition) writeAcquisition(acquisition);
  writeSummary(summary, cfg);

  return calculatedXlsx(wb);
}
