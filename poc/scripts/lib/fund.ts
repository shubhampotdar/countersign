/**
 * "Fund II — 2026 Operating Budget vs Actuals": a mid-size asset-management
 * workbook of a different shape from the deal models (monthly budget and
 * actuals by GL line, a variance sheet, and a by-property roll-up).
 */
import ExcelJS from 'exceljs';
import { recalcXlsx } from '../../src/engine/xlsx/write';
import { GREY_TEXT, NAVY, NUM, PCT1, USD, colL, header, prng, put, section, title, toBuffer, totalRow, type V } from './xl';

/** drift = actual NOI run-rate relative to budget (1.02 = 2% ahead) */
export interface FundProperty { name: string; market: string; sf: number; budgetNoi: number; drift: number; priorYear: number; linkedSheet?: string }

export interface FundConfig {
  /** months of actuals booked (10 = through October) */
  actualMonths: number;
  properties: FundProperty[];
  forecast: 'budget' | 'runRate';
  cols: { priorYear: boolean; q4Forecast: boolean };
  acquisitionSheet: boolean;
  /** extra actual adjustments: line -> month -> value */
  actualOverrides?: Record<string, Record<number, number>>;
}

const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
type Line = { key: string; label: string; kind: 'rev' | 'exp' | 'cap'; annual: number };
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
const SEASON = [0.98, 0.97, 1.0, 1.0, 1.01, 1.03, 1.06, 1.07, 1.02, 0.99, 0.94, 0.93];

export function fundProperties(): FundProperty[] {
  const r = prng(2027);
  const base: Array<[string, string, number]> = [
    ['Oakland Tech Center', 'Oakland', 186000], ['Peninsula Corporate Park', 'San Mateo', 142000], ['Diablo Business Center', 'Walnut Creek', 98000],
    ['Capitol Mall Tower', 'Sacramento', 224000], ['Stevens Creek Offices', 'San Jose', 118000], ['Emeryville Labs', 'Emeryville', 76000],
    ['Natomas Gateway', 'Sacramento', 132000], ['Mission Valley Plaza', 'San Diego', 104000],
  ];
  return base.map(([name, market, sf]) => {
    const budgetNoi = Math.round((sf * (14 + r() * 10)) / 1000) * 1000;
    return { name, market, sf, budgetNoi, drift: Math.round((0.93 + r() * 0.12) * 1000) / 1000, priorYear: Math.round(budgetNoi * (0.9 + r() * 0.08) / 1000) * 1000 };
  });
}

export function baseFundConfig(): FundConfig {
  return { actualMonths: 8, properties: fundProperties(), forecast: 'budget', cols: { priorYear: true, q4Forecast: false }, acquisitionSheet: false };
}

export const cloneFund = (c: FundConfig): FundConfig => ({
  ...c, properties: c.properties.map((p) => ({ ...p })), cols: { ...c.cols },
  actualOverrides: c.actualOverrides ? JSON.parse(JSON.stringify(c.actualOverrides)) : undefined,
});

/** Deterministic monthly amount for a GL line (budget), and the "actual" for that month. */
function monthly(line: Line, m: number) { return Math.round(line.annual / 12 * SEASON[m] / 100) * 100; }
function actual(line: Line, m: number) {
  const r = prng(line.key.length * 1000 + m * 37 + line.annual % 997);
  const drift = line.kind === 'rev' ? 0.97 + r() * 0.05 : line.kind === 'exp' ? 0.94 + r() * 0.14 : 0.6 + r() * 0.8;
  return Math.round(monthly(line, m) * drift / 100) * 100;
}

export async function buildFund(cfg: FundConfig): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Harbor Way Partners';
  wb.created = new Date('2026-01-12T09:00:00Z');
  const sum = wb.addWorksheet('Summary');
  const bud = wb.addWorksheet('Budget', { views: [{ state: 'frozen', xSplit: 1, ySplit: 4 }] });
  const act = wb.addWorksheet('Actuals', { views: [{ state: 'frozen', xSplit: 1, ySplit: 4 }] });
  const vr = wb.addWorksheet('Variance', { views: [{ state: 'frozen', xSplit: 1, ySplit: 4 }] });
  const bp = wb.addWorksheet('By Property', { views: [{ state: 'frozen', ySplit: 4 }] });
  const acq = cfg.acquisitionSheet ? wb.addWorksheet('Lakeside Plaza') : null;

  // ---------------------------------------------------------------- GL layout shared by Budget / Actuals / Variance
  type GRow = { key?: string; label?: string; section?: string; total?: 'rev' | 'exp' | 'cap' | 'noi' | 'cf' };
  const rows: GRow[] = [
    { section: 'Revenue' }, ...LINES.filter((l) => l.kind === 'rev').map((l) => ({ key: l.key, label: l.label })), { total: 'rev', label: 'Total revenue' }, {},
    { section: 'Operating expenses' }, ...LINES.filter((l) => l.kind === 'exp').map((l) => ({ key: l.key, label: l.label })), { total: 'exp', label: 'Total operating expenses' }, {},
    { total: 'noi', label: 'Net operating income' }, {},
    { section: 'Capital' }, ...LINES.filter((l) => l.kind === 'cap').map((l) => ({ key: l.key, label: l.label })), { total: 'cap', label: 'Total capital' }, {},
    { total: 'cf', label: 'Cash flow after capital' },
  ];
  const FIRST = 5;
  const pos: Record<string, number> = {};
  rows.forEach((row, i) => { if (row.key) pos[row.key] = FIRST + i; if (row.total) pos[`t_${row.total}`] = FIRST + i; });
  const range = (kind: string) => {
    const keys = LINES.filter((l) => l.kind === kind).map((l) => pos[l.key]);
    return [Math.min(...keys), Math.max(...keys)];
  };
  const TOT = 14; // column N: full year / YTD
  const writeGl = (ws: ExcelJS.Worksheet, heading: string, sub: string, value: (l: Line, m: number) => V, totalLabel: string) => {
    ws.columns = [{ width: 30 }, ...MONTHS.map(() => ({ width: 12 })), { width: 14 }];
    title(ws, heading, sub);
    put(ws, 3, 1, 'Month', { color: GREY_TEXT });
    MONTHS.forEach((_, i) => put(ws, 3, 2 + i, i + 1, { color: GREY_TEXT, fmt: '0', align: 'right' }));
    header(ws, 4, ['GL line', ...MONTHS, totalLabel]);
    rows.forEach((row, i) => {
      const r = FIRST + i;
      if (row.section) { section(ws, r, row.section, TOT); return; }
      if (!row.label) return;
      put(ws, r, 1, row.label);
      for (let m = 0; m < 12; m++) {
        const c = 2 + m, L = colL(c);
        let v: V;
        if (row.key) v = value(LINES.find((l) => l.key === row.key)!, m);
        else if (row.total === 'noi') v = `=${L}${pos.t_rev}-${L}${pos.t_exp}`;
        else if (row.total === 'cf') v = `=${L}${pos.t_noi}-${L}${pos.t_cap}`;
        else { const [a, b] = range(row.total!); v = `=SUM(${L}${a}:${L}${b})`; }
        if (v !== null) put(ws, r, c, v, { fmt: USD, input: !!row.key });
      }
      put(ws, r, TOT, `=SUM(B${r}:M${r})`, { fmt: USD });
      if (row.total) totalRow(ws, r, TOT);
    });
  };
  writeGl(bud, 'Fund II — 2026 Operating Budget', 'Portfolio total, eight office properties · approved by the board in December 2025', (l, m) => monthly(l, m), 'Full year');
  writeGl(act, 'Fund II — 2026 Actuals', `Booked through ${MONTHS[cfg.actualMonths - 1]} · from the property managers’ monthly reports`, (l, m) => {
    if (m >= cfg.actualMonths) return null;
    return cfg.actualOverrides?.[l.key]?.[m + 1] ?? actual(l, m);
  }, 'Year to date');

  // ---------------------------------------------------------------- Variance
  vr.columns = [{ width: 30 }, ...MONTHS.map(() => ({ width: 12 })), { width: 14 }, { width: 14 }, { width: 10 }];
  title(vr, 'Variance — Actual less Budget', 'Favourable revenue and unfavourable expense variances are positive and negative respectively');
  put(vr, 3, 1, 'Month', { color: GREY_TEXT });
  MONTHS.forEach((_, i) => put(vr, 3, 2 + i, i + 1, { color: GREY_TEXT, fmt: '0', align: 'right' }));
  header(vr, 4, ['GL line', ...MONTHS, 'YTD variance', 'YTD budget', 'YTD %']);
  rows.forEach((row, i) => {
    const r = FIRST + i;
    if (row.section) { section(vr, r, row.section, 16); return; }
    if (!row.label) return;
    put(vr, r, 1, row.label);
    for (let m = 0; m < 12; m++) {
      const L = colL(2 + m);
      put(vr, r, 2 + m, `=IF(${L}$3>Summary!$B$5,"",Actuals!${L}${r}-Budget!${L}${r})`, { fmt: USD });
    }
    put(vr, r, 14, `=SUM(B${r}:M${r})`, { fmt: USD });
    put(vr, r, 15, `=SUMIF(Budget!$B$3:$M$3,"<="&Summary!$B$5,Budget!B${r}:M${r})`, { fmt: USD });
    put(vr, r, 16, `=IFERROR(N${r}/O${r},0)`, { fmt: PCT1 });
    if (row.total) totalRow(vr, r, 16);
  });

  // ---------------------------------------------------------------- By Property
  const pk = ['name', 'market', 'sf', 'budget', 'ytdBudget', 'ytdActual', 'variance', 'varPct', 'forecast', ...(cfg.cols.q4Forecast ? ['q4'] : []), ...(cfg.cols.priorYear ? ['prior'] : []), 'noiPsf'];
  const pc: Record<string, number> = {};
  pk.forEach((k, i) => { pc[k] = i + 1; });
  const PL = (k: string, r: number) => `${colL(pc[k])}${r}`;
  bp.columns = pk.map((k) => ({ width: k === 'name' ? 28 : k === 'market' ? 14 : 14 }));
  title(bp, 'NOI by Property', 'Full-year budget, year to date and forecast');
  header(bp, 4, pk.map((k) => ({
    name: 'Property', market: 'Market', sf: 'Rentable SF', budget: 'FY budget NOI', ytdBudget: 'YTD budget', ytdActual: 'YTD actual', variance: 'Variance',
    varPct: 'Variance %', forecast: 'FY forecast', q4: 'Q4 forecast', prior: 'Prior-year NOI', noiPsf: 'Forecast NOI/SF',
  } as Record<string, string>)[k]));
  const BP_FIRST = 5, BP_LAST = BP_FIRST + cfg.properties.length - 1, BP_TOTAL = BP_LAST + 1;
  cfg.properties.forEach((p, i) => {
    const r = BP_FIRST + i;
    put(bp, r, pc.name, p.name, { input: true });
    put(bp, r, pc.market, p.market, { input: true });
    put(bp, r, pc.sf, p.sf, { input: true, fmt: NUM });
    put(bp, r, pc.budget, p.linkedSheet ? `='${p.linkedSheet}'!$B$11` : p.budgetNoi, { input: !p.linkedSheet, fmt: USD });
    put(bp, r, pc.ytdBudget, `=${PL('budget', r)}*Summary!$B$5/12`, { fmt: USD });
    put(bp, r, pc.ytdActual, Math.round((p.budgetNoi * cfg.actualMonths / 12) * p.drift / 1000) * 1000, { input: true, fmt: USD });
    put(bp, r, pc.variance, `=${PL('ytdActual', r)}-${PL('ytdBudget', r)}`, { fmt: USD });
    put(bp, r, pc.varPct, `=IFERROR(${PL('variance', r)}/${PL('ytdBudget', r)},0)`, { fmt: PCT1 });
    put(bp, r, pc.forecast, cfg.forecast === 'budget'
      ? `=${PL('ytdActual', r)}+${PL('budget', r)}*(12-Summary!$B$5)/12`
      : `=${PL('ytdActual', r)}/Summary!$B$5*12`, { fmt: USD });
    if (cfg.cols.q4Forecast) put(bp, r, pc.q4, `=${PL('forecast', r)}-${PL('ytdActual', r)}`, { fmt: USD });
    if (cfg.cols.priorYear) put(bp, r, pc.prior, p.priorYear, { input: true, fmt: USD });
    put(bp, r, pc.noiPsf, `=${PL('forecast', r)}/${PL('sf', r)}`, { fmt: '"$"#,##0.00' });
  });
  put(bp, BP_TOTAL, 1, 'Fund II total');
  for (const k of ['sf', 'budget', 'ytdBudget', 'ytdActual', 'variance', 'forecast', ...(cfg.cols.q4Forecast ? ['q4'] : []), ...(cfg.cols.priorYear ? ['prior'] : [])]) {
    put(bp, BP_TOTAL, pc[k], `=SUM(${PL(k, BP_FIRST)}:${PL(k, BP_LAST)})`, { fmt: k === 'sf' ? NUM : USD });
  }
  put(bp, BP_TOTAL, pc.varPct, `=IFERROR(${PL('variance', BP_TOTAL)}/${PL('ytdBudget', BP_TOTAL)},0)`, { fmt: PCT1 });
  put(bp, BP_TOTAL, pc.noiPsf, `=${PL('forecast', BP_TOTAL)}/${PL('sf', BP_TOTAL)}`, { fmt: '"$"#,##0.00' });
  totalRow(bp, BP_TOTAL, pk.length);

  // ---------------------------------------------------------------- acquisition detail (optional)
  if (acq) {
    acq.columns = [{ width: 34 }, { width: 16 }, { width: 30 }];
    title(acq, 'Lakeside Plaza — Acquisition Budget', 'Closed 15 October 2026 · stub-period budget through December');
    const items: Array<[string, V, string?]> = [
      ['Purchase price', 41250000, USD], ['Closing date', new Date(Date.UTC(2026, 9, 15)), 'mmm d, yyyy'], ['Rentable SF', 96000, NUM],
      ['In-place NOI (annual)', 2640000, USD], ['Going-in cap rate', '=B8/B5', PCT1], ['Months owned in 2026', 2.5, '0.0'],
      ['2026 NOI (stub period)', '=B8/12*B10', USD], ['NOI per SF', '=B11/B7', '"$"#,##0.00'],
    ];
    items.forEach(([label, v, fmt], i) => { put(acq, 5 + i, 1, label); put(acq, 5 + i, 2, v, { fmt, input: typeof v !== 'string' }); });
  }

  // ---------------------------------------------------------------- Summary
  sum.columns = [{ width: 36 }, { width: 18 }, { width: 40 }];
  title(sum, 'Fund II — 2026 Budget vs Actuals', 'Portfolio summary for the quarterly board pack');
  put(sum, 4, 1, 'Reporting', { bold: true, color: NAVY });
  put(sum, 5, 1, 'Months of actuals'); put(sum, 5, 2, cfg.actualMonths, { input: true, fmt: '0' }); put(sum, 5, 3, `through ${MONTHS[cfg.actualMonths - 1]} 2026`, { color: GREY_TEXT });
  const s: Array<[string, string, string]> = [
    ['YTD revenue', `=Actuals!N${pos.t_rev}`, USD],
    ['YTD revenue vs budget', `=Variance!P${pos.t_rev}`, PCT1],
    ['YTD operating expenses', `=Actuals!N${pos.t_exp}`, USD],
    ['YTD expenses vs budget', `=Variance!P${pos.t_exp}`, PCT1],
    ['YTD NOI', `=Actuals!N${pos.t_noi}`, USD],
    ['YTD NOI vs budget', `=Variance!P${pos.t_noi}`, PCT1],
    ['Full-year NOI budget', `=Budget!N${pos.t_noi}`, USD],
    ['Full-year NOI forecast (by property)', `='By Property'!${PL('forecast', BP_TOTAL)}`, USD],
    ['Forecast vs budget', `='By Property'!${PL('forecast', BP_TOTAL)}/'By Property'!${PL('budget', BP_TOTAL)}-1`, PCT1],
    ['YTD capital spend', `=Actuals!N${pos.t_cap}`, USD],
    ['Properties', `=COUNTA('By Property'!A${BP_FIRST}:A${BP_LAST})`, '0'],
  ];
  put(sum, 7, 1, 'Portfolio', { bold: true, color: NAVY });
  s.forEach(([label, f, fmt], i) => { put(sum, 8 + i, 1, label); put(sum, 8 + i, 2, f, { fmt }); });

  return recalcXlsx(await toBuffer(wb));
}
