/**
 * "Bayview Medical Portfolio": a three-building medical office acquisition model,
 * built from code so every seeded version can differ from the previous one in
 * exactly the intended ways (rows, columns, sheets, formulas, inputs, formats).
 *
 * About 3,500 formula cells across 10-12 sheets: a 48-tenant rent roll, a
 * 120-month cash flow, a monthly debt schedule, a capital plan, a sensitivity
 * grid and returns. Every formula is written the way Excel would hold it after
 * the structural edit (inserted rows widen SUM ranges, renamed sheets are
 * renamed inside formulas, and so on).
 */
import ExcelJS from 'exceljs';
import { recalcXlsx } from '../../src/engine/xlsx/write';
import {
  DATE, GREY_TEXT, MONTH, MULT, NAVY, NUM, NUM1, PCT1, PCT2, USD, USD2,
  colL, d, header, prng, put, restyle, section, title, toBuffer, totalRow, type V,
} from './xl';

export type Prop = 'BMP' | 'SCM' | 'MHC';
export interface Tenant {
  name: string; prop: Prop; suite: string; recovery: string; credit: string;
  sf: number; start: Date; end: Date; rent: number; bump: number;
}
export interface CapexProject { name: string; prop: Prop; category: string; status: string; year: number; budget: number; contingency: number }

export interface Inputs {
  price: number; closingCosts: number; closingDate: Date; hold: number;
  ltv: number; rate: number; sofr: number; spread: number; capStrike: number; amort: number; io: number; targetDscr: number; targetDy: number;
  growth: number; vacancy: number; recoveries: number; expGrowth: number; mgmt: number; reserve: number;
  exitCap: number; selling: number; discount: number;
}

export interface BayviewConfig {
  tenants: Tenant[];
  capex: CapexProject[];
  rentRoll: { credit: boolean; recovery: boolean };
  capexCols: { category: boolean; status: boolean };
  propertiesParking: boolean;
  sheets: { saleComps: boolean; lenderQuotes: boolean; expirations: boolean; tenantCredit: boolean; capexName: string; sensName: string };
  growth: 'flat' | 'schedule';
  growthSchedule: number[];
  debt: 'fixed' | 'floating';
  loanSizing: 'ltv' | 'dscr' | 'debtYield';
  exitOnForwardNoi: boolean;
  mgmtFeeOnCollected: boolean;
  goingInOnTotalCost: boolean;
  inputs: Inputs;
  /** typed numbers pasted over the monthly operating expense formulas (months 1..n) */
  hardcodeOpex?: number[];
  /** a typed number pasted over the year-1 interest formula on the annual cash flow */
  hardcodeInterestY1?: number;
  icFormatting: boolean;
  summaryRollover: boolean;
  propertyOpex: Record<Prop, number>;
}

export const PROPERTIES: Record<Prop, { name: string; city: string; built: number; sf: number; parking: number; alloc: number }> = {
  BMP: { name: 'Bayview Medical Pavilion', city: 'San Francisco', built: 2004, sf: 72000, parking: 210, alloc: 0.46 },
  SCM: { name: 'Sutter Creek Medical Office', city: 'Roseville', built: 2011, sf: 54000, parking: 240, alloc: 0.29 },
  MHC: { name: 'Marina Health Center', city: 'San Francisco', built: 1998, sf: 38000, parking: 95, alloc: 0.25 },
};
const PROP_ORDER: Prop[] = ['BMP', 'SCM', 'MHC'];

const NAMES: Record<Prop, string[]> = {
  BMP: ['Bayview Orthopedic Associates', 'Pacific Dental Partners', 'Golden Gate Dermatology', 'Harbor Cardiology Group', 'Sunset Pediatrics',
    'Northshore Imaging Center', 'Coastal Women’s Health', 'Presidio Eye Institute', 'Embarcadero Physical Therapy', 'Mission Bay Oncology',
    'Twin Peaks Family Medicine', 'Russian Hill Allergy & Asthma', 'Bayside Urgent Care', 'Marin Sleep Center', 'Union Square Plastic Surgery',
    'Sea Cliff Audiology', 'Telegraph Hill Podiatry', 'Lombard Behavioral Health'],
  SCM: ['Sutter Creek Primary Care', 'Delta Kidney Specialists', 'Valley Endocrinology', 'Riverbend Gastroenterology', 'Oakmont Neurology',
    'Foothill Pain Management', 'Cedar Grove Pharmacy', 'Granite Bay Orthodontics', 'Amador Vision Care', 'Placer Hearing & Balance',
    'Gold Country Urology', 'Sierra Wound Care', 'Highland Chiropractic', 'Pine Street Lab Services', 'Folsom Sports Medicine',
    'Brookside Pulmonology', 'Clearwater Rheumatology'],
  MHC: ['Marina Health Primary Care', 'Fort Mason Dental Group', 'Crissy Field Physical Therapy', 'Cow Hollow Dermatology', 'Chestnut Street Pediatrics',
    'Palace Cardiology', 'Bay Bridge Imaging', 'Fillmore Women’s Clinic', 'Lands End Ophthalmology', 'Aquatic Park Orthopedics',
    'Golden Bay Infusion Center', 'Pacific Heights Psychiatry', 'Marina Medical Billing'],
};
const RENT_RANGE: Record<Prop, [number, number]> = { BMP: [46, 54], SCM: [36, 44], MHC: [48, 58] };
/** average suite size so each building lands at roughly 90% leased */
const AVG_SF: Record<Prop, number> = { BMP: 3600, SCM: 2850, MHC: 2600 };
const CREDIT = ['Not rated', 'Not rated', 'Health system', 'BBB', 'BBB-', 'A-', 'Not rated', 'Private practice'];

function hash(s: string) {
  let h = 2166136261;
  for (let i = 0; i < s.length; i++) h = Math.imul(h ^ s.charCodeAt(i), 16777619);
  return h >>> 0;
}

export function makeTenant(name: string, prop: Prop, suite: string): Tenant {
  const r = prng(hash(name));
  const [lo, hi] = RENT_RANGE[prop];
  const startYear = 2018 + Math.floor(r() * 8);
  const term = 7 + Math.floor(r() * 8);
  const startMonth = 1 + Math.floor(r() * 12);
  const end = d(startYear + term, startMonth, 1);
  end.setUTCDate(end.getUTCDate() - 1);
  return {
    name, prop, suite,
    recovery: r() < 0.72 ? 'NNN' : r() < 0.5 ? 'Base year' : 'Modified gross',
    credit: CREDIT[Math.floor(r() * CREDIT.length)],
    sf: Math.round((AVG_SF[prop] * (0.45 + 1.1 * r())) / 50) * 50,
    start: d(startYear, startMonth, 1),
    end,
    rent: Math.round((lo + r() * (hi - lo)) * 4) / 4,
    bump: [0.025, 0.03, 0.03, 0.035][Math.floor(r() * 4)],
  };
}

export function initialTenants(): Tenant[] {
  const out: Tenant[] = [];
  for (const p of PROP_ORDER) {
    NAMES[p].forEach((n, i) => {
      const floor = 1 + Math.floor(i / 6);
      out.push(makeTenant(n, p, `${floor}${String(((i % 6) + 1) * 10).padStart(2, '0')}`));
    });
  }
  return out;
}

export function initialCapex(): CapexProject[] {
  return [
    { name: 'Roof replacement', prop: 'BMP', category: 'Building envelope', status: 'Planned', year: 2, budget: 1150000, contingency: 0.1 },
    { name: 'Chiller replacement', prop: 'BMP', category: 'Mechanical', status: 'Planned', year: 3, budget: 880000, contingency: 0.1 },
    { name: 'Lobby renovation', prop: 'BMP', category: 'Common area', status: 'Bidding', year: 1, budget: 420000, contingency: 0.15 },
    { name: 'Elevator modernization', prop: 'BMP', category: 'Vertical transport', status: 'Planned', year: 4, budget: 640000, contingency: 0.1 },
    { name: 'Parking deck repairs', prop: 'BMP', category: 'Site', status: 'Planned', year: 6, budget: 310000, contingency: 0.1 },
    { name: 'Restroom ADA upgrades', prop: 'SCM', category: 'Life safety & ADA', status: 'Bidding', year: 1, budget: 260000, contingency: 0.1 },
    { name: 'Parking lot resurfacing', prop: 'SCM', category: 'Site', status: 'Planned', year: 2, budget: 340000, contingency: 0.1 },
    { name: 'HVAC rooftop units', prop: 'SCM', category: 'Mechanical', status: 'Planned', year: 5, budget: 720000, contingency: 0.1 },
    { name: 'Exterior paint', prop: 'SCM', category: 'Building envelope', status: 'Planned', year: 7, budget: 190000, contingency: 0.1 },
    { name: 'Fire alarm panel', prop: 'MHC', category: 'Life safety & ADA', status: 'In progress', year: 1, budget: 150000, contingency: 0.05 },
    { name: 'Window sealant', prop: 'MHC', category: 'Building envelope', status: 'Planned', year: 3, budget: 230000, contingency: 0.1 },
    { name: 'Seismic retrofit study', prop: 'MHC', category: 'Structural', status: 'Planned', year: 2, budget: 120000, contingency: 0.2 },
    { name: 'Boiler replacement', prop: 'MHC', category: 'Mechanical', status: 'Planned', year: 6, budget: 410000, contingency: 0.1 },
    { name: 'Tenant corridor refresh', prop: 'MHC', category: 'Common area', status: 'Planned', year: 8, budget: 260000, contingency: 0.1 },
    { name: 'Building automation upgrade', prop: 'BMP', category: 'Mechanical', status: 'Planned', year: 9, budget: 380000, contingency: 0.1 },
  ];
}

export function baseConfig(): BayviewConfig {
  return {
    tenants: initialTenants(),
    capex: initialCapex(),
    rentRoll: { credit: false, recovery: true },
    capexCols: { category: true, status: false },
    propertiesParking: false,
    sheets: { saleComps: true, lenderQuotes: true, expirations: false, tenantCredit: false, capexName: 'Capex', sensName: 'Sensitivity' },
    growth: 'flat',
    growthSchedule: [0.03, 0.04, 0.0375, 0.035, 0.0325, 0.03, 0.03, 0.03, 0.0275, 0.0275],
    debt: 'fixed',
    loanSizing: 'ltv',
    exitOnForwardNoi: false,
    mgmtFeeOnCollected: false,
    goingInOnTotalCost: false,
    inputs: {
      price: 84500000, closingCosts: 0.0175, closingDate: d(2027, 3, 31), hold: 10,
      ltv: 0.6, rate: 0.0615, sofr: 0.0385, spread: 0.0225, capStrike: 0.045, amort: 30, io: 24, targetDscr: 1.3, targetDy: 0.09,
      growth: 0.03, vacancy: 0.06, recoveries: 0.72, expGrowth: 0.03, mgmt: 0.03, reserve: 0.3,
      exitCap: 0.0625, selling: 0.015, discount: 0.085,
    },
    icFormatting: false,
    summaryRollover: false,
    propertyOpex: { BMP: 15.5, SCM: 13.25, MHC: 14.75 },
  };
}

export const clone = (c: BayviewConfig): BayviewConfig => ({
  ...c,
  tenants: c.tenants.map((t) => ({ ...t })),
  capex: c.capex.map((p) => ({ ...p })),
  rentRoll: { ...c.rentRoll }, capexCols: { ...c.capexCols }, sheets: { ...c.sheets },
  growthSchedule: [...c.growthSchedule], inputs: { ...c.inputs }, propertyOpex: { ...c.propertyOpex },
  hardcodeOpex: c.hardcodeOpex ? [...c.hardcodeOpex] : undefined,
});

const qs = (n: string) => (/^[A-Za-z_][A-Za-z0-9_]*$/.test(n) ? n : `'${n.replace(/'/g, "''")}'`);
const MONTHS = 120;
const M_FIRST = 2, M_LAST = M_FIRST + MONTHS - 1; // B .. DQ
const YEARS = 10;

export async function buildBayview(cfg: BayviewConfig): Promise<Buffer> {
  const I = cfg.inputs;
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Harbor Way Partners';
  wb.created = new Date('2026-10-20T09:00:00Z');
  const S = {
    sum: 'Summary', asm: 'Assumptions', props: 'Properties', rr: 'Rent Roll', exp: 'Lease Expirations', credit: 'Tenant Credit',
    mcf: 'Monthly CF', acf: 'Annual CF', debt: 'Debt', capex: cfg.sheets.capexName, sens: cfg.sheets.sensName, ret: 'Returns',
    comps: 'Sale Comps', quotes: 'Lender Quotes',
  };
  const ref = (sheet: string, r: number, c: number, abs = true) => `${qs(sheet)}!${abs ? '$' : ''}${colL(c)}${abs ? '$' : ''}${r}`;
  const rng = (sheet: string, r1: number, c1: number, r2: number, c2: number) => `${qs(sheet)}!$${colL(c1)}$${r1}:$${colL(c2)}$${r2}`;

  // ------------------------------------------------------------ layout: Assumptions
  type ARow = { key?: keyof Inputs | 'loan' | 'pmt' | 'su_price' | 'su_cc' | 'su_uses' | 'su_loan' | 'su_equity' | 'su_sources' | 'su_check'; label?: string; section?: string; fmt?: string; note?: string };
  const aRows: ARow[] = [
    { section: 'Acquisition' },
    { key: 'price', label: 'Purchase price', fmt: USD },
    { key: 'closingCosts', label: 'Closing costs', fmt: PCT2, note: 'of purchase price' },
    { key: 'closingDate', label: 'Closing date', fmt: DATE },
    { key: 'hold', label: 'Hold period (years)', fmt: '0' },
    {},
    { section: 'Financing' },
    { key: 'ltv', label: 'Maximum loan-to-value', fmt: PCT1 },
    { key: 'loan', label: 'Loan amount', fmt: USD },
    { key: 'rate', label: 'Interest rate (underwriting)', fmt: PCT2 },
    ...(cfg.debt === 'floating' ? [
      { key: 'sofr', label: 'SOFR (forward curve average)', fmt: PCT2, note: 'Chatham forward curve, 6 Nov' } as ARow,
      { key: 'spread', label: 'Spread over SOFR', fmt: PCT2 } as ARow,
      { key: 'capStrike', label: 'SOFR cap strike', fmt: PCT2, note: '3-year cap purchased at closing' } as ARow,
    ] : []),
    { key: 'amort', label: 'Amortization (years)', fmt: '0' },
    { key: 'io', label: 'Interest-only period (months)', fmt: '0' },
    { key: 'pmt', label: 'Monthly payment after interest-only', fmt: USD },
    { key: 'targetDscr', label: 'Lender minimum DSCR (sizing)', fmt: MULT },
    { key: 'targetDy', label: 'Lender minimum debt yield (sizing)', fmt: PCT1 },
    {},
    { section: 'Operations' },
    { key: 'growth', label: 'Rent growth', fmt: PCT1, note: 'per year' },
    { key: 'vacancy', label: 'Vacancy & credit loss', fmt: PCT1, note: 'of gross potential rent' },
    { key: 'recoveries', label: 'Expense recoveries', fmt: PCT1, note: 'share of operating expenses billed back' },
    { key: 'expGrowth', label: 'Expense growth', fmt: PCT1, note: 'per year' },
    { key: 'mgmt', label: 'Management fee', fmt: PCT1, note: 'of effective gross revenue' },
    { key: 'reserve', label: 'Capital reserve ($/SF)', fmt: USD2, note: 'per rentable SF per year' },
    {},
    { section: 'Exit' },
    { key: 'exitCap', label: 'Exit cap rate', fmt: PCT2 },
    { key: 'selling', label: 'Selling costs', fmt: PCT1, note: 'of gross sale price' },
    { key: 'discount', label: 'Discount rate', fmt: PCT1, note: 'for NPV' },
    {},
    { section: 'Sources & Uses' },
    { key: 'su_price', label: 'Purchase price', fmt: USD },
    { key: 'su_cc', label: 'Closing costs', fmt: USD },
    { key: 'su_uses', label: 'Total uses', fmt: USD },
    { key: 'su_loan', label: 'Senior loan', fmt: USD },
    { key: 'su_equity', label: 'Sponsor equity', fmt: USD },
    { key: 'su_sources', label: 'Total sources', fmt: USD },
    { key: 'su_check', label: 'Sources less uses (check)', fmt: USD },
  ];
  const aPos: Record<string, number> = {};
  aRows.forEach((row, i) => { if (row.key) aPos[row.key] = 4 + i; });
  const A = (k: string) => ref(S.asm, aPos[k], 2);

  // ------------------------------------------------------------ layout: Properties
  const pc: Record<string, number> = {};
  {
    const keys = ['name', 'code', 'city', 'built', ...(cfg.propertiesParking ? ['parking'] : []), 'sf', 'leased', 'occ', 'alloc', 'price', 'psf', 'opex', 'opexTotal'];
    keys.forEach((k, i) => { pc[k] = i + 1; });
  }
  const P_HDR = 4, P_FIRST = 5, P_TOTAL = P_FIRST + PROP_ORDER.length;

  // ------------------------------------------------------------ layout: Rent Roll
  const rc: Record<string, number> = {};
  {
    const keys = ['tenant', ...(cfg.rentRoll.credit ? ['credit'] : []), 'prop', 'suite', ...(cfg.rentRoll.recovery ? ['recovery'] : []),
      'sf', 'start', 'end', 'rent', 'bump', 'annual', 'pct', 'expYear', 'remaining'];
    keys.forEach((k, i) => { rc[k] = i + 1; });
  }
  const RR_W = Object.keys(rc).length;
  const tenants = [...cfg.tenants].sort((a, b) => PROP_ORDER.indexOf(a.prop) - PROP_ORDER.indexOf(b.prop) || a.suite.localeCompare(b.suite));
  const RR_HDR = 4, RR_FIRST = 5, RR_LAST = RR_FIRST + tenants.length - 1, RR_TOTAL = RR_LAST + 1, RR_BP_HDR = RR_TOTAL + 2;
  const RR_BP_FIRST = RR_BP_HDR + 1, RR_BP_TOTAL = RR_BP_FIRST + PROP_ORDER.length;
  const rrCol = (k: string) => rng(S.rr, RR_FIRST, rc[k], RR_LAST, rc[k]);

  // ------------------------------------------------------------ layout: cash flows, debt, capex
  const M = { month: 3, year: 4, date: 5, gpr: 7, vac: 8, recov: 9, egr: 10, opex: 12, mgmt: 13, topex: 14, noi: 15, capex: 16, reserves: 17, cfbds: 18, interest: 19, principal: 20, cfads: 21 };
  const o = cfg.growth === 'schedule' ? 2 : 0;
  const AC = {
    year: 3, yearEnd: 4, sched: 5, index: 6,
    gpr: 6 + o, vac: 7 + o, recov: 8 + o, egr: 9 + o, opex: 11 + o, mgmt: 12 + o, topex: 13 + o, noi: 14 + o, capex: 15 + o, reserves: 16 + o,
    cfbds: 17 + o, interest: 18 + o, principal: 19 + o, cfads: 20 + o, ds: 22 + o, dscr: 23 + o, dy: 24 + o, coc: 25 + o,
  };
  const Y_FIRST = 2, Y_LAST = Y_FIRST + YEARS - 1; // B..K
  const D_FIRST = 6, D_LAST = D_FIRST + MONTHS - 1, D_TOTAL = D_LAST + 2;
  const cc: Record<string, number> = {};
  {
    const keys = ['name', 'prop', ...(cfg.capexCols.category ? ['category'] : []), ...(cfg.capexCols.status ? ['status'] : []), 'year', 'budget', 'cont', 'total'];
    keys.forEach((k, i) => { cc[k] = i + 1; });
    cc.y1 = keys.length + 1;
  }
  const C_HDR = 5, C_FIRST = 6, C_LAST = C_FIRST + cfg.capex.length - 1, C_TOTAL = C_LAST + 1;
  const CX_W = cc.y1 + YEARS - 1;

  // returns
  const R = { year: 3, price: 4, cc: 5, loan: 6, cfbds: 7, ds: 8, sale: 9, selling: 10, repay: 11, unlev: 12, lev: 13, uirr: 15, lirr: 16, mult: 17, npv: 18, profit: 19, peak: 20 };
  const R_FIRST = 2, R_LAST = R_FIRST + YEARS; // B (year 0) .. L (year 10)

  // ============================================================ sheets in workbook order
  const sum = wb.addWorksheet(S.sum, { views: [{ state: 'frozen', ySplit: 3 }] });
  const asm = wb.addWorksheet(S.asm, { views: [{ state: 'frozen', ySplit: 2 }] });
  const props = wb.addWorksheet(S.props);
  const rr = wb.addWorksheet(S.rr, { views: [{ state: 'frozen', xSplit: 1, ySplit: RR_HDR }] });
  const exp = cfg.sheets.expirations ? wb.addWorksheet(S.exp) : null;
  const credit = cfg.sheets.tenantCredit ? wb.addWorksheet(S.credit) : null;
  const mcf = wb.addWorksheet(S.mcf, { views: [{ state: 'frozen', xSplit: 1, ySplit: 5 }] });
  const acf = wb.addWorksheet(S.acf, { views: [{ state: 'frozen', xSplit: 1, ySplit: 4 }] });
  const debt = wb.addWorksheet(S.debt, { views: [{ state: 'frozen', ySplit: 5 }] });
  const cx = wb.addWorksheet(S.capex, { views: [{ state: 'frozen', ySplit: C_HDR }] });
  const sens = wb.addWorksheet(S.sens);
  const ret = wb.addWorksheet(S.ret);
  const comps = cfg.sheets.saleComps ? wb.addWorksheet(S.comps) : null;
  const quotes = cfg.sheets.lenderQuotes ? wb.addWorksheet(S.quotes) : null;

  // ------------------------------------------------------------ Assumptions
  asm.columns = [{ width: 38 }, { width: 16 }, { width: 40 }];
  title(asm, 'Bayview Medical Portfolio — Assumptions', 'USD · blue = input, black = formula');
  aRows.forEach((row, i) => {
    const r = 4 + i;
    if (row.section) { section(asm, r, row.section, 3); return; }
    if (!row.key) return;
    put(asm, r, 1, row.label!);
    if (row.note) put(asm, r, 3, row.note, { color: GREY_TEXT });
    const k = row.key;
    let v: V;
    let input = false;
    switch (k) {
      case 'loan':
        v = cfg.loanSizing === 'ltv' ? `=B${aPos.price}*B${aPos.ltv}`
          : cfg.loanSizing === 'dscr'
            ? `=MIN(B${aPos.price}*B${aPos.ltv},${ref(S.acf, AC.noi, Y_FIRST, false)}/B${aPos.targetDscr}/(-PMT(B${aPos.rate}/12,B${aPos.amort}*12,1)*12))`
            : `=MIN(B${aPos.price}*B${aPos.ltv},${ref(S.acf, AC.noi, Y_FIRST, false)}/B${aPos.targetDy})`;
        break;
      case 'pmt': v = `=-PMT(B${aPos.rate}/12,B${aPos.amort}*12,B${aPos.loan})`; break;
      case 'su_price': v = `=B${aPos.price}`; break;
      case 'su_cc': v = `=B${aPos.price}*B${aPos.closingCosts}`; break;
      case 'su_uses': v = `=B${aPos.su_price}+B${aPos.su_cc}`; break;
      case 'su_loan': v = `=B${aPos.loan}`; break;
      case 'su_equity': v = `=B${aPos.su_uses}-B${aPos.su_loan}`; break;
      case 'su_sources': v = `=B${aPos.su_loan}+B${aPos.su_equity}`; break;
      case 'su_check': v = `=B${aPos.su_sources}-B${aPos.su_uses}`; break;
      default: v = I[k as keyof Inputs] as V; input = true;
    }
    put(asm, r, 2, v, { fmt: row.fmt, input });
    if (k === 'su_uses' || k === 'su_sources') totalRow(asm, r, 2);
    if (k === 'su_check') asm.getCell(r, 1).font = { italic: true, color: { argb: GREY_TEXT } };
  });

  // ------------------------------------------------------------ Properties
  props.columns = Object.keys(pc).map((k) => ({ width: k === 'name' ? 30 : k === 'city' ? 16 : 13 }));
  title(props, 'Properties', 'Three medical office buildings acquired as one portfolio');
  header(props, P_HDR, Object.keys(pc).map((k) => ({
    name: 'Property', code: 'Code', city: 'City', built: 'Year built', parking: 'Parking spaces', sf: 'Rentable SF', leased: 'Leased SF', occ: 'Occupancy',
    alloc: 'Price allocation', price: 'Allocated price', psf: 'Price per SF', opex: 'Opex ($/SF)', opexTotal: 'Annual opex',
  } as Record<string, string>)[k]));
  PROP_ORDER.forEach((p, i) => {
    const r = P_FIRST + i;
    const info = PROPERTIES[p];
    put(props, r, pc.name, info.name, { input: true });
    put(props, r, pc.code, p, { input: true, align: 'right' });
    put(props, r, pc.city, info.city, { input: true });
    put(props, r, pc.built, info.built, { input: true, fmt: '0' });
    if (cfg.propertiesParking) put(props, r, pc.parking, info.parking, { input: true, fmt: NUM });
    put(props, r, pc.sf, info.sf, { input: true, fmt: NUM });
    put(props, r, pc.leased, `=SUMIF(${rrCol('prop')},${colL(pc.code)}${r},${rrCol('sf')})`, { fmt: NUM });
    put(props, r, pc.occ, `=${colL(pc.leased)}${r}/${colL(pc.sf)}${r}`, { fmt: PCT1 });
    put(props, r, pc.alloc, info.alloc, { input: true, fmt: PCT1 });
    put(props, r, pc.price, `=${A('price')}*${colL(pc.alloc)}${r}`, { fmt: USD });
    put(props, r, pc.psf, `=${colL(pc.price)}${r}/${colL(pc.sf)}${r}`, { fmt: USD2 });
    put(props, r, pc.opex, cfg.propertyOpex[p], { input: true, fmt: USD2 });
    put(props, r, pc.opexTotal, `=${colL(pc.sf)}${r}*${colL(pc.opex)}${r}`, { fmt: USD });
  });
  {
    const r = P_TOTAL, f = P_FIRST, l = P_TOTAL - 1;
    put(props, r, 1, 'Portfolio');
    if (cfg.propertiesParking) put(props, r, pc.parking, `=SUM(${colL(pc.parking)}${f}:${colL(pc.parking)}${l})`, { fmt: NUM });
    for (const k of ['sf', 'leased', 'alloc', 'price', 'opexTotal']) put(props, r, pc[k], `=SUM(${colL(pc[k])}${f}:${colL(pc[k])}${l})`, { fmt: k === 'alloc' ? PCT1 : k === 'price' || k === 'opexTotal' ? USD : NUM });
    put(props, r, pc.occ, `=${colL(pc.leased)}${r}/${colL(pc.sf)}${r}`, { fmt: PCT1 });
    put(props, r, pc.psf, `=${colL(pc.price)}${r}/${colL(pc.sf)}${r}`, { fmt: USD2 });
    put(props, r, pc.opex, `=${colL(pc.opexTotal)}${r}/${colL(pc.sf)}${r}`, { fmt: USD2 });
    totalRow(props, r, Object.keys(pc).length);
  }
  const PROP_SF_TOTAL = ref(S.props, P_TOTAL, pc.sf);
  const PROP_OPEX_TOTAL = ref(S.props, P_TOTAL, pc.opexTotal);

  // ------------------------------------------------------------ Rent Roll
  rr.columns = Object.keys(rc).map((k) => ({ width: k === 'tenant' ? 32 : k === 'recovery' || k === 'credit' ? 15 : k === 'remaining' ? 13 : 12 }));
  title(rr, 'Rent Roll — Bayview Medical Portfolio', 'In-place leases at closing · sorted by property and suite');
  header(rr, RR_HDR, Object.keys(rc).map((k) => ({
    tenant: 'Tenant', credit: 'Credit rating', prop: 'Property', suite: 'Suite', recovery: 'Recovery type', sf: 'Leased SF', start: 'Lease start', end: 'Lease end',
    rent: 'Rent ($/SF)', bump: 'Annual bumps', annual: 'Annual rent', pct: '% of rent', expYear: 'Expiry year', remaining: 'Remaining term (yrs)',
  } as Record<string, string>)[k]));
  const L = (k: string, r: number) => `${colL(rc[k])}${r}`;
  tenants.forEach((t, i) => {
    const r = RR_FIRST + i;
    put(rr, r, rc.tenant, t.name, { input: true });
    if (cfg.rentRoll.credit) put(rr, r, rc.credit, t.credit, { input: true });
    put(rr, r, rc.prop, t.prop, { input: true, align: 'right' });
    put(rr, r, rc.suite, t.suite, { input: true, align: 'right' });
    if (cfg.rentRoll.recovery) put(rr, r, rc.recovery, t.recovery, { input: true });
    put(rr, r, rc.sf, t.sf, { input: true, fmt: NUM });
    put(rr, r, rc.start, t.start, { input: true, fmt: DATE });
    put(rr, r, rc.end, t.end, { input: true, fmt: DATE });
    put(rr, r, rc.rent, t.rent, { input: true, fmt: USD2 });
    put(rr, r, rc.bump, t.bump, { input: true, fmt: PCT1 });
    put(rr, r, rc.annual, `=${L('sf', r)}*${L('rent', r)}`, { fmt: USD });
    put(rr, r, rc.pct, `=${L('annual', r)}/$${colL(rc.annual)}$${RR_TOTAL}`, { fmt: PCT1 });
    put(rr, r, rc.expYear, `=YEAR(${L('end', r)})`, { fmt: '0' });
    put(rr, r, rc.remaining, `=MAX(0,(${L('end', r)}-${A('closingDate')})/365.25)`, { fmt: NUM1 });
  });
  {
    const r = RR_TOTAL, f = RR_FIRST, l = RR_LAST;
    put(rr, r, 1, 'Total / weighted average');
    put(rr, r, rc.sf, `=SUM(${L('sf', f)}:${L('sf', l)})`, { fmt: NUM });
    put(rr, r, rc.rent, `=IFERROR(${L('annual', r)}/${L('sf', r)},0)`, { fmt: USD2 });
    put(rr, r, rc.annual, `=SUM(${L('annual', f)}:${L('annual', l)})`, { fmt: USD });
    put(rr, r, rc.pct, `=SUM(${L('pct', f)}:${L('pct', l)})`, { fmt: PCT1 });
    put(rr, r, rc.remaining, `=SUMPRODUCT(${L('remaining', f)}:${L('remaining', l)},${L('annual', f)}:${L('annual', l)})/${L('annual', r)}`, { fmt: NUM1 });
    totalRow(rr, r, RR_W);
    if (cfg.icFormatting) restyle(rr, r, 1, r, RR_W, { fill: 'FFF3F4F6' });
  }
  put(rr, RR_BP_HDR, 1, 'By property', { bold: true, color: NAVY });
  put(rr, RR_BP_HDR, rc.sf, 'Leased SF', { bold: true, color: NAVY, align: 'right' });
  put(rr, RR_BP_HDR, rc.annual, 'Annual rent', { bold: true, color: NAVY, align: 'right' });
  put(rr, RR_BP_HDR, rc.pct, '% of rent', { bold: true, color: NAVY, align: 'right' });
  PROP_ORDER.forEach((p, i) => {
    const r = RR_BP_FIRST + i;
    put(rr, r, 1, PROPERTIES[p].name);
    put(rr, r, rc.prop, p, { align: 'right' });
    put(rr, r, rc.sf, `=SUMIF($${colL(rc.prop)}$${RR_FIRST}:$${colL(rc.prop)}$${RR_LAST},${L('prop', r)},$${colL(rc.sf)}$${RR_FIRST}:$${colL(rc.sf)}$${RR_LAST})`, { fmt: NUM });
    put(rr, r, rc.annual, `=SUMIF($${colL(rc.prop)}$${RR_FIRST}:$${colL(rc.prop)}$${RR_LAST},${L('prop', r)},$${colL(rc.annual)}$${RR_FIRST}:$${colL(rc.annual)}$${RR_LAST})`, { fmt: USD });
    put(rr, r, rc.pct, `=${L('annual', r)}/$${colL(rc.annual)}$${RR_TOTAL}`, { fmt: PCT1 });
  });
  put(rr, RR_BP_TOTAL, 1, 'Portfolio');
  put(rr, RR_BP_TOTAL, rc.sf, `=SUM(${L('sf', RR_BP_FIRST)}:${L('sf', RR_BP_TOTAL - 1)})`, { fmt: NUM });
  put(rr, RR_BP_TOTAL, rc.annual, `=SUM(${L('annual', RR_BP_FIRST)}:${L('annual', RR_BP_TOTAL - 1)})`, { fmt: USD });
  put(rr, RR_BP_TOTAL, rc.pct, `=SUM(${L('pct', RR_BP_FIRST)}:${L('pct', RR_BP_TOTAL - 1)})`, { fmt: PCT1 });
  totalRow(rr, RR_BP_TOTAL, RR_W);
  const RR_RENT_TOTAL = ref(S.rr, RR_TOTAL, rc.annual);
  const RR_SF_TOTAL = ref(S.rr, RR_TOTAL, rc.sf);
  const RR_WALT = ref(S.rr, RR_TOTAL, rc.remaining);

  // ------------------------------------------------------------ Lease Expirations (optional)
  const EXP_FIRST = 5, EXP_LAST = EXP_FIRST + YEARS - 1, EXP_TOTAL = EXP_LAST + 1;
  if (exp) {
    exp.columns = [{ width: 12 }, { width: 14 }, { width: 14 }, { width: 12 }, { width: 16 }, { width: 12 }, { width: 14 }];
    title(exp, 'Lease Expiration Schedule', 'Leases expiring by calendar year, from the rent roll');
    header(exp, 4, ['Year', 'Leases', 'SF expiring', '% of SF', 'Rent expiring', '% of rent', 'Cumulative %']);
    for (let i = 0; i < YEARS; i++) {
      const r = EXP_FIRST + i;
      put(exp, r, 1, 2027 + i, { fmt: '0', input: true });
      put(exp, r, 2, `=COUNTIF(${rrCol('expYear')},A${r})`, { fmt: '0' });
      put(exp, r, 3, `=SUMIF(${rrCol('expYear')},A${r},${rrCol('sf')})`, { fmt: NUM });
      put(exp, r, 4, `=C${r}/${RR_SF_TOTAL}`, { fmt: PCT1 });
      put(exp, r, 5, `=SUMIF(${rrCol('expYear')},A${r},${rrCol('annual')})`, { fmt: USD });
      put(exp, r, 6, `=E${r}/${RR_RENT_TOTAL}`, { fmt: PCT1 });
      put(exp, r, 7, i === 0 ? `=F${r}` : `=G${r - 1}+F${r}`, { fmt: PCT1 });
    }
    put(exp, EXP_TOTAL, 1, 'Total');
    for (const c of [2, 3, 5]) put(exp, EXP_TOTAL, c, `=SUM(${colL(c)}${EXP_FIRST}:${colL(c)}${EXP_LAST})`, { fmt: c === 5 ? USD : NUM });
    put(exp, EXP_TOTAL, 4, `=C${EXP_TOTAL}/${RR_SF_TOTAL}`, { fmt: PCT1 });
    put(exp, EXP_TOTAL, 6, `=E${EXP_TOTAL}/${RR_RENT_TOTAL}`, { fmt: PCT1 });
    totalRow(exp, EXP_TOTAL, 7);
  }

  // ------------------------------------------------------------ Tenant Credit (optional)
  if (credit) {
    credit.columns = [{ width: 32 }, { width: 16 }, { width: 16 }, { width: 12 }, { width: 14 }];
    title(credit, 'Tenant Credit Watchlist', 'Largest tenants and those flagged by the lender');
    header(credit, 4, ['Tenant', 'Rating', 'Annual rent', '% of rent', 'Flag']);
    const watch = tenants.slice().sort((a, b) => b.sf * b.rent - a.sf * a.rent).slice(0, 8);
    watch.forEach((t, i) => {
      const r = 5 + i;
      put(credit, r, 1, t.name, { input: true });
      put(credit, r, 2, t.credit, { input: true });
      put(credit, r, 3, `=SUMIF(${rrCol('tenant')},A${r},${rrCol('annual')})`, { fmt: USD });
      put(credit, r, 4, `=C${r}/${RR_RENT_TOTAL}`, { fmt: PCT1 });
      put(credit, r, 5, `=IF(OR(B${r}="Not rated",D${r}>0.05),"Watch","OK")`);
    });
    put(credit, 14, 1, 'Watchlist share of rent');
    put(credit, 14, 4, '=SUM(D5:D12)', { fmt: PCT1, bold: true });
  }

  // ------------------------------------------------------------ Monthly CF
  mcf.columns = [{ width: 32 }, ...Array.from({ length: MONTHS }, () => ({ width: 12 }))];
  title(mcf, 'Monthly Cash Flow', '120 months from closing · rolls up to the annual cash flow');
  put(mcf, M.month, 1, 'Month', { bold: true });
  put(mcf, M.year, 1, 'Year');
  put(mcf, M.date, 1, 'Month ending');
  const mRows: Array<[number, string, (c: string) => string, boolean?]> = [
    [M.gpr, 'Gross potential rent', (c) => cfg.growth === 'flat'
      ? `=${RR_RENT_TOTAL}/12*(1+${A('growth')})^(${c}$${M.year}-1)`
      : `=${RR_RENT_TOTAL}/12*INDEX(${rng(S.acf, AC.index, Y_FIRST, AC.index, Y_LAST)},1,${c}$${M.year})`],
    [M.vac, 'Vacancy & credit loss', (c) => `=-${c}${M.gpr}*${A('vacancy')}`],
    [M.recov, 'Expense recoveries', (c) => `=-${c}${M.opex}*${A('recoveries')}`],
    [M.egr, 'Effective gross revenue', (c) => `=${c}${M.gpr}+${c}${M.vac}+${c}${M.recov}`, true],
    [M.opex, 'Operating expenses', (c) => `=-${PROP_OPEX_TOTAL}/12*(1+${A('expGrowth')})^(${c}$${M.year}-1)`],
    [M.mgmt, 'Management fee', (c) => cfg.mgmtFeeOnCollected ? `=-(${c}${M.gpr}+${c}${M.vac})*${A('mgmt')}` : `=-${c}${M.egr}*${A('mgmt')}`],
    [M.topex, 'Total operating expenses', (c) => `=${c}${M.opex}+${c}${M.mgmt}`, true],
    [M.noi, 'Net operating income', (c) => `=${c}${M.egr}+${c}${M.topex}`, true],
    [M.capex, 'Capital projects', (c) => `=-INDEX(${rng(S.capex, C_TOTAL, cc.y1, C_TOTAL, cc.y1 + YEARS - 1)},1,${c}$${M.year})/12`],
    [M.reserves, 'Capital reserves', () => `=-${PROP_SF_TOTAL}*${A('reserve')}/12`],
    [M.cfbds, 'Cash flow before debt service', (c) => `=${c}${M.noi}+${c}${M.capex}+${c}${M.reserves}`, true],
    [M.interest, 'Interest', (c) => `=-INDEX(${rng(S.debt, D_FIRST, 4, D_LAST, 4)},${c}$${M.month})`],
    [M.principal, 'Principal', (c) => `=-INDEX(${rng(S.debt, D_FIRST, 5, D_LAST, 5)},${c}$${M.month})`],
    [M.cfads, 'Cash flow after debt service', (c) => `=${c}${M.cfbds}+${c}${M.interest}+${c}${M.principal}`, true],
  ];
  for (let m = 1; m <= MONTHS; m++) {
    const c = M_FIRST + m - 1, L1 = colL(c);
    put(mcf, M.month, c, m, { bold: true, fmt: '"Month "0', align: 'right' });
    put(mcf, M.year, c, `=ROUNDUP(${L1}${M.month}/12,0)`, { fmt: '0' });
    put(mcf, M.date, c, `=EOMONTH(${A('closingDate')},${L1}${M.month})`, { fmt: MONTH });
    for (const [row, , f] of mRows) {
      const hc = row === M.opex && cfg.hardcodeOpex && m <= cfg.hardcodeOpex.length ? cfg.hardcodeOpex[m - 1] : undefined;
      put(mcf, row, c, hc !== undefined ? hc : f(L1), { fmt: USD });
    }
  }
  for (const [row, label, , total] of mRows) {
    put(mcf, row, 1, label);
    if (total) totalRow(mcf, row, M_LAST);
  }

  // ------------------------------------------------------------ Annual CF
  acf.columns = [{ width: 34 }, ...Array.from({ length: YEARS }, () => ({ width: 14 }))];
  title(acf, 'Annual Cash Flow', 'Sum of the monthly cash flow by year from closing');
  put(acf, AC.year, 1, 'Year', { bold: true });
  put(acf, AC.yearEnd, 1, 'Year ending');
  if (cfg.growth === 'schedule') {
    put(acf, AC.sched, 1, 'Rent growth (broker schedule)');
    put(acf, AC.index, 1, 'Rent index');
  }
  const aMirror: Array<[keyof typeof AC, keyof typeof M, string, boolean?]> = [
    ['gpr', 'gpr', 'Gross potential rent'], ['vac', 'vac', 'Vacancy & credit loss'], ['recov', 'recov', 'Expense recoveries'],
    ['egr', 'egr', 'Effective gross revenue', true], ['opex', 'opex', 'Operating expenses'], ['mgmt', 'mgmt', 'Management fee'],
    ['topex', 'topex', 'Total operating expenses', true], ['noi', 'noi', 'Net operating income', true], ['capex', 'capex', 'Capital projects'],
    ['reserves', 'reserves', 'Capital reserves'], ['cfbds', 'cfbds', 'Cash flow before debt service', true], ['interest', 'interest', 'Interest'],
    ['principal', 'principal', 'Principal'], ['cfads', 'cfads', 'Cash flow after debt service', true],
  ];
  const yearsRange = rng(S.mcf, M.year, M_FIRST, M.year, M_LAST);
  for (let y = 1; y <= YEARS; y++) {
    const c = Y_FIRST + y - 1, L1 = colL(c);
    put(acf, AC.year, c, y, { fmt: '"Year "0', bold: true, align: 'right' });
    put(acf, AC.yearEnd, c, `=YEAR(${A('closingDate')})+${L1}${AC.year}`, { fmt: '0' });
    if (cfg.growth === 'schedule') {
      put(acf, AC.sched, c, cfg.growthSchedule[y - 1], { input: true, fmt: PCT2 });
      put(acf, AC.index, c, y === 1 ? 1 : `=${colL(c - 1)}${AC.index}*(1+${L1}${AC.sched})`, { fmt: '0.0000', input: y === 1 });
    }
    for (const [ak, mk] of aMirror) {
      const v = ak === 'interest' && y === 1 && cfg.hardcodeInterestY1 !== undefined ? cfg.hardcodeInterestY1
        : `=SUMIF(${yearsRange},${L1}$${AC.year},${qs(S.mcf)}!$${colL(M_FIRST)}${M[mk]}:$${colL(M_LAST)}${M[mk]})`;
      put(acf, AC[ak], c, v, { fmt: USD });
    }
    put(acf, AC.ds, c, `=-(${L1}${AC.interest}+${L1}${AC.principal})`, { fmt: USD });
    put(acf, AC.dscr, c, `=${L1}${AC.noi}/${L1}${AC.ds}`, { fmt: MULT });
    put(acf, AC.dy, c, `=${L1}${AC.noi}/${A('loan')}`, { fmt: PCT1 });
    put(acf, AC.coc, c, `=${L1}${AC.cfads}/${A('su_equity')}`, { fmt: PCT1 });
  }
  for (const [ak, , label, total] of aMirror) { put(acf, AC[ak], 1, label); if (total) totalRow(acf, AC[ak], Y_LAST); }
  put(acf, AC.ds, 1, 'Debt service');
  put(acf, AC.dscr, 1, 'Debt service coverage');
  put(acf, AC.dy, 1, 'Debt yield');
  put(acf, AC.coc, 1, 'Cash-on-cash return');
  acf.addConditionalFormatting({
    ref: `${colL(Y_FIRST)}${AC.dscr}:${colL(Y_LAST)}${AC.dscr}`,
    rules: [{ type: 'cellIs', operator: 'lessThan', priority: 1, formulae: ['1.3'], style: { font: { color: { argb: 'FF9C0006' }, bold: true }, fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFFC7CE' } } } }],
  });
  if (cfg.icFormatting) restyle(acf, AC.year, Y_FIRST, AC.year, Y_LAST, { fill: NAVY, color: 'FFFFFFFF' });

  // ------------------------------------------------------------ Debt
  debt.columns = [{ width: 9 }, { width: 12 }, { width: 16 }, { width: 14 }, { width: 14 }, { width: 14 }, { width: 16 }];
  title(debt, 'Senior Loan Schedule', cfg.debt === 'floating' ? 'Floating rate: SOFR (capped) plus spread, monthly' : 'Fixed rate, monthly; interest-only period then amortizing');
  header(debt, 5, ['Month', 'Date', 'Beginning balance', 'Interest', 'Principal', 'Payment', 'Ending balance']);
  for (let m = 1; m <= MONTHS; m++) {
    const r = D_FIRST + m - 1;
    put(debt, r, 1, m, { fmt: '0' });
    put(debt, r, 2, `=EOMONTH(${A('closingDate')},A${r})`, { fmt: MONTH });
    put(debt, r, 3, m === 1 ? `=${A('loan')}` : `=G${r - 1}`, { fmt: USD });
    put(debt, r, 4, cfg.debt === 'fixed' ? `=C${r}*${A('rate')}/12` : `=C${r}*(MIN(${A('sofr')},${A('capStrike')})+${A('spread')})/12`, { fmt: USD });
    put(debt, r, 5, `=F${r}-D${r}`, { fmt: USD });
    put(debt, r, 6, `=IF(A${r}<=${A('io')},D${r},${A('pmt')})`, { fmt: USD });
    put(debt, r, 7, `=C${r}-E${r}`, { fmt: USD });
  }
  put(debt, D_TOTAL, 1, 'Total');
  put(debt, D_TOTAL, 4, `=SUM(D${D_FIRST}:D${D_LAST})`, { fmt: USD });
  put(debt, D_TOTAL, 5, `=SUM(E${D_FIRST}:E${D_LAST})`, { fmt: USD });
  put(debt, D_TOTAL, 6, `=SUM(F${D_FIRST}:F${D_LAST})`, { fmt: USD });
  totalRow(debt, D_TOTAL, 7);
  const LOAN_AT_EXIT = ref(S.debt, D_LAST, 7);

  // ------------------------------------------------------------ Capex / Capital Plan
  cx.columns = Array.from({ length: CX_W }, (_, i) => ({ width: i === 0 ? 30 : i < cc.year - 1 ? 16 : 12 }));
  title(cx, S.capex === 'Capex' ? 'Capital Expenditures' : 'Capital Plan', 'Projects by year from closing, including contingency');
  const cxHdr: (string | number)[] = [];
  for (const k of Object.keys(cc)) if (k !== 'y1') cxHdr.push(({ name: 'Project', prop: 'Property', category: 'Category', status: 'Status', year: 'Year', budget: 'Budget', cont: 'Contingency', total: 'Total' } as Record<string, string>)[k]);
  header(cx, C_HDR, cxHdr);
  header(cx, C_HDR, Array.from({ length: YEARS }, (_, i) => i + 1), cc.y1, '"Year "0');
  cfg.capex.forEach((p, i) => {
    const r = C_FIRST + i;
    put(cx, r, cc.name, p.name, { input: true });
    put(cx, r, cc.prop, p.prop, { input: true, align: 'right' });
    if (cfg.capexCols.category) put(cx, r, cc.category, p.category, { input: true });
    if (cfg.capexCols.status) put(cx, r, cc.status, p.status, { input: true });
    put(cx, r, cc.year, p.year, { input: true, fmt: '0' });
    put(cx, r, cc.budget, p.budget, { input: true, fmt: USD });
    put(cx, r, cc.cont, p.contingency, { input: true, fmt: PCT1 });
    put(cx, r, cc.total, `=${colL(cc.budget)}${r}*(1+${colL(cc.cont)}${r})`, { fmt: USD });
    for (let y = 0; y < YEARS; y++) {
      const c = cc.y1 + y;
      put(cx, r, c, `=IF($${colL(cc.year)}${r}=${colL(c)}$${C_HDR},$${colL(cc.total)}${r},0)`, { fmt: USD });
    }
  });
  put(cx, C_TOTAL, 1, 'Total capital projects');
  for (const c of [cc.budget, cc.total, ...Array.from({ length: YEARS }, (_, i) => cc.y1 + i)]) {
    put(cx, C_TOTAL, c, `=SUM(${colL(c)}${C_FIRST}:${colL(c)}${C_LAST})`, { fmt: USD });
  }
  totalRow(cx, C_TOTAL, CX_W);

  // ------------------------------------------------------------ Returns
  ret.columns = [{ width: 34 }, ...Array.from({ length: YEARS + 1 }, () => ({ width: 14 }))];
  title(ret, 'Returns', 'Unlevered and levered cash flows, sale at the end of year 10');
  put(ret, R.year, 1, 'Year', { bold: true });
  const rLabels: Array<[keyof typeof R, string]> = [
    ['price', 'Purchase price'], ['cc', 'Closing costs'], ['loan', 'Loan proceeds'], ['cfbds', 'Cash flow before debt service'], ['ds', 'Debt service'],
    ['sale', 'Gross sale price'], ['selling', 'Selling costs'], ['repay', 'Loan repayment'], ['unlev', 'Unlevered cash flow'], ['lev', 'Levered cash flow'],
    ['uirr', 'Unlevered IRR'], ['lirr', 'Levered IRR'], ['mult', 'Equity multiple'], ['npv', 'NPV at discount rate'], ['profit', 'Profit'], ['peak', 'Peak equity'],
  ];
  for (const [k, label] of rLabels) put(ret, R[k], 1, label);
  const LC = colL(R_LAST);
  const forwardNoi = `${ref(S.acf, AC.noi, Y_LAST, false)}*(1+${A('growth')})`;
  for (let y = 0; y <= YEARS; y++) {
    const c = R_FIRST + y, L1 = colL(c);
    put(ret, R.year, c, y, { fmt: '"Year "0', bold: true, align: 'right' });
    if (y === 0) {
      put(ret, R.price, c, `=-${A('su_price')}`, { fmt: USD });
      put(ret, R.cc, c, `=-${A('su_cc')}`, { fmt: USD });
      put(ret, R.loan, c, `=${A('su_loan')}`, { fmt: USD });
    } else {
      put(ret, R.cfbds, c, `=${qs(S.acf)}!${colL(c - 1)}${AC.cfbds}`, { fmt: USD });
      put(ret, R.ds, c, `=-${qs(S.acf)}!${colL(c - 1)}${AC.ds}`, { fmt: USD });
    }
    if (y === YEARS) {
      put(ret, R.sale, c, cfg.exitOnForwardNoi ? `=${forwardNoi}/${A('exitCap')}` : `=${ref(S.acf, AC.noi, Y_LAST, false)}/${A('exitCap')}`, { fmt: USD });
      put(ret, R.selling, c, `=-${L1}${R.sale}*${A('selling')}`, { fmt: USD });
      put(ret, R.repay, c, `=-${LOAN_AT_EXIT}`, { fmt: USD });
    }
    put(ret, R.unlev, c, `=${L1}${R.price}+${L1}${R.cc}+${L1}${R.cfbds}+${L1}${R.sale}+${L1}${R.selling}`, { fmt: USD });
    put(ret, R.lev, c, `=SUM(${L1}${R.price}:${L1}${R.repay})`, { fmt: USD });
  }
  totalRow(ret, R.lev, R_LAST);
  put(ret, R.uirr, 2, `=IRR(B${R.unlev}:${LC}${R.unlev})`, { fmt: cfg.icFormatting ? PCT2 : PCT1 });
  put(ret, R.lirr, 2, `=IRR(B${R.lev}:${LC}${R.lev})`, { fmt: cfg.icFormatting ? PCT2 : PCT1, bold: true });
  put(ret, R.mult, 2, `=SUM(C${R.lev}:${LC}${R.lev})/-B${R.lev}`, { fmt: MULT });
  put(ret, R.npv, 2, `=NPV(${A('discount')},C${R.lev}:${LC}${R.lev})+B${R.lev}`, { fmt: USD });
  put(ret, R.profit, 2, `=SUM(B${R.lev}:${LC}${R.lev})`, { fmt: USD });
  put(ret, R.peak, 2, `=-B${R.lev}`, { fmt: USD });

  // ------------------------------------------------------------ Sensitivity
  sens.columns = [{ width: 36 }, { width: 14 }, ...Array.from({ length: 7 }, () => ({ width: 13 }))];
  title(sens, 'Sensitivity', 'Exit cap rate against NOI at exit (closed form, from the annual cash flow)');
  const sh: Array<[string, string, string]> = [
    ['Cash flow after debt service, years 1–10', `=SUM(${ref(S.acf, AC.cfads, Y_FIRST, false)}:${colL(Y_LAST)}${AC.cfads})`, USD],
    ['Forward NOI at exit', `=${forwardNoi}`, USD],
    ['Loan balance at exit', `=${LOAN_AT_EXIT}`, USD],
    ['Sponsor equity', `=${A('su_equity')}`, USD],
    ['Selling costs', `=${A('selling')}`, PCT1],
  ];
  sh.forEach(([label, f, fmt], i) => { put(sens, 5 + i, 1, label); put(sens, 5 + i, 2, f, { fmt }); });
  const grid = (hdrRow: number, heading: string, f: (c: string, r: number) => string, fmt: string) => {
    put(sens, hdrRow - 1, 1, heading, { bold: true, color: NAVY });
    put(sens, hdrRow, 2, 'Exit cap ↓ / NOI →', { italic: true, color: GREY_TEXT });
    for (let j = 0; j < 7; j++) put(sens, hdrRow, 3 + j, -0.15 + j * 0.05, { fmt: '+0%;-0%;0%', bold: true, align: 'right' });
    for (let i = 0; i < 7; i++) {
      const r = hdrRow + 1 + i;
      put(sens, r, 2, 0.055 + i * 0.0025, { fmt: PCT2, bold: true, input: true });
      for (let j = 0; j < 7; j++) put(sens, r, 3 + j, f(colL(3 + j), r), { fmt });
    }
  };
  grid(12, 'Equity multiple', (c, r) => `=($B$5+$B$6*(1+${c}$12)/$B${r}*(1-$B$9)-$B$7)/$B$8`, MULT);
  grid(22, 'Profit ($)', (c, r) => `=$B$5+$B$6*(1+${c}$22)/$B${r}*(1-$B$9)-$B$7-$B$8`, USD);

  // ------------------------------------------------------------ Summary
  sum.columns = [{ width: 40 }, { width: 18 }, { width: 44 }];
  title(sum, 'Bayview Medical Portfolio — Summary', 'Three medical office buildings · 164,000 SF · San Francisco Bay Area');
  type SRow = { label?: string; section?: string; f?: string; fmt?: string; note?: string; headline?: boolean };
  const sRows: SRow[] = [
    { section: 'Deal' },
    { label: 'Purchase price', f: `=${A('price')}`, fmt: USD },
    { label: 'Price per SF', f: `=${A('price')}/${PROP_SF_TOTAL}`, fmt: USD2 },
    { label: 'Rentable SF', f: `=${PROP_SF_TOTAL}`, fmt: NUM },
    { label: 'Occupancy', f: `=${RR_SF_TOTAL}/${PROP_SF_TOTAL}`, fmt: PCT1 },
    { label: 'Weighted average lease term (years)', f: `=${RR_WALT}`, fmt: NUM1 },
    ...(cfg.summaryRollover ? [{ label: 'Rent rolling in 2027–2029', f: `=SUM(${ref(S.exp, EXP_FIRST, 6, false)}:F${EXP_FIRST + 2})`, fmt: PCT1, note: 'from the lease expiration schedule' }] : []),
    { section: 'Operations' },
    { label: 'Year-1 NOI', f: `=${ref(S.acf, AC.noi, Y_FIRST, false)}`, fmt: USD },
    { label: 'Going-in cap rate', f: cfg.goingInOnTotalCost ? `=${ref(S.acf, AC.noi, Y_FIRST, false)}/${A('su_uses')}` : `=${ref(S.acf, AC.noi, Y_FIRST, false)}/${A('price')}`, fmt: PCT2, note: cfg.goingInOnTotalCost ? 'on total cost including closing costs' : 'on purchase price' },
    { section: 'Financing' },
    { label: 'Loan amount', f: `=${A('loan')}`, fmt: USD },
    { label: 'Loan-to-value', f: `=${A('loan')}/${A('price')}`, fmt: PCT1 },
    { label: 'Year-1 debt yield', f: `=${ref(S.acf, AC.dy, Y_FIRST, false)}`, fmt: PCT1 },
    { label: 'Minimum debt service coverage', f: `=MIN(${ref(S.acf, AC.dscr, Y_FIRST, false)}:${colL(Y_LAST)}${AC.dscr})`, fmt: MULT },
    { section: 'Returns' },
    { label: 'Sponsor equity', f: `=${A('su_equity')}`, fmt: USD },
    { label: 'Levered IRR', f: `=${ref(S.ret, R.lirr, 2, false)}`, fmt: cfg.icFormatting ? PCT2 : PCT1, headline: true },
    { label: 'Unlevered IRR', f: `=${ref(S.ret, R.uirr, 2, false)}`, fmt: cfg.icFormatting ? PCT2 : PCT1, headline: true },
    { label: 'Equity multiple', f: `=${ref(S.ret, R.mult, 2, false)}`, fmt: MULT, headline: true },
    { label: 'Profit', f: `=${ref(S.ret, R.profit, 2, false)}`, fmt: USD },
  ];
  sRows.forEach((row, i) => {
    const r = 4 + i;
    if (row.section) { section(sum, r, row.section, 3); return; }
    put(sum, r, 1, row.label!);
    put(sum, r, 2, row.f!, { fmt: row.fmt });
    if (row.note) put(sum, r, 3, row.note, { color: GREY_TEXT });
    if (cfg.icFormatting && row.headline) { restyle(sum, r, 1, r, 2, { bold: true, fill: 'FFFFF4D6' }); }
  });

  // ------------------------------------------------------------ data-only sheets
  if (comps) {
    comps.columns = [{ width: 30 }, { width: 16 }, { width: 10 }, { width: 12 }, { width: 14 }, { width: 12 }, { width: 10 }];
    title(comps, 'Sale Comparables', 'From the broker’s offering memorandum, September 2026');
    header(comps, 4, ['Property', 'City', 'Sold', 'SF', 'Price', 'Price/SF', 'Cap rate']);
    const cr = prng(77);
    const cities = ['San Francisco', 'Oakland', 'San Mateo', 'Walnut Creek', 'Roseville', 'Sacramento', 'San Jose', 'Palo Alto'];
    const names = ['Mission Medical Plaza', 'Lakeshore Health Center', 'Peninsula MOB', 'Ygnacio Medical Arts', 'Eureka Medical Office', 'Capitol Health Pavilion',
      'Willow Glen Medical', 'Stanford Ave MOB', 'Bayshore Clinic Building', 'Diablo Valley Medical', 'Hillsdale Medical Center', 'Natomas Health Plaza'];
    names.forEach((n, i) => {
      const r = 5 + i, sf = Math.round((30000 + cr() * 60000) / 100) * 100, psf = 380 + cr() * 220;
      put(comps, r, 1, n, { input: true }); put(comps, r, 2, cities[i % cities.length], { input: true });
      put(comps, r, 3, 2024 + Math.floor(cr() * 3), { input: true, fmt: '0' }); put(comps, r, 4, sf, { input: true, fmt: NUM });
      put(comps, r, 5, Math.round(sf * psf / 10000) * 10000, { input: true, fmt: USD });
      put(comps, r, 6, `=E${r}/D${r}`, { fmt: USD2 }); put(comps, r, 7, Math.round((0.055 + cr() * 0.02) * 10000) / 10000, { input: true, fmt: PCT2 });
    });
    put(comps, 18, 1, 'Average'); put(comps, 18, 6, '=AVERAGE(F5:F16)', { fmt: USD2 }); put(comps, 18, 7, '=AVERAGE(G5:G16)', { fmt: PCT2 });
    put(comps, 19, 1, 'Median'); put(comps, 19, 6, '=MEDIAN(F5:F16)', { fmt: USD2 }); put(comps, 19, 7, '=MEDIAN(G5:G16)', { fmt: PCT2 });
    totalRow(comps, 18, 7);
  }
  if (quotes) {
    quotes.columns = [{ width: 26 }, { width: 12 }, { width: 10 }, { width: 10 }, { width: 10 }, { width: 12 }];
    title(quotes, 'Lender Quotes', 'Indicative terms received in October 2026');
    header(quotes, 4, ['Lender', 'Rate', 'LTV', 'Term', 'Fee', 'All-in rate']);
    const q: Array<[string, number, number, number, number]> = [
      ['Bank of the West', 0.0605, 0.6, 5, 0.0075], ['Pacific Western', 0.0595, 0.6, 7, 0.01], ['Mesa Life Insurance', 0.0585, 0.55, 10, 0.005],
      ['Golden State CMBS', 0.0625, 0.65, 10, 0.01], ['Harbor Credit Fund', 0.0725, 0.7, 3, 0.0125],
    ];
    q.forEach(([n, rate, ltv, term, fee], i) => {
      const r = 5 + i;
      put(quotes, r, 1, n, { input: true }); put(quotes, r, 2, rate, { input: true, fmt: PCT2 }); put(quotes, r, 3, ltv, { input: true, fmt: PCT1 });
      put(quotes, r, 4, term, { input: true, fmt: '0' }); put(quotes, r, 5, fee, { input: true, fmt: PCT2 }); put(quotes, r, 6, `=B${r}+E${r}/D${r}`, { fmt: PCT2 });
    });
  }

  const raw = await toBuffer(wb);
  return recalcXlsx(raw);
}
