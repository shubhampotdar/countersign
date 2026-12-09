/**
 * What the Bayview model is built from: the three buildings, the 48 tenants and 15 capital
 * projects, the inputs, and the switches each seeded version flips (see scenarios.ts). The tenants
 * are generated from their names, so a tenant added in a later version gets the same lease terms
 * every time.
 */
import { seededRandom, utcDate } from '../xl';

export type Prop = 'BMP' | 'SCM' | 'MHC';

export interface Tenant {
  name: string;
  /** building code */
  prop: Prop;
  suite: string;
  /** NNN, base year or modified gross */
  recovery: string;
  credit: string;
  sf: number;
  start: Date;
  end: Date;
  /** annual rent per SF */
  rent: number;
  /** annual rent increase */
  bump: number;
}

export interface CapexProject {
  name: string;
  /** building code */
  prop: Prop;
  category: string;
  status: string;
  /** year from closing in which it is spent */
  year: number;
  budget: number;
  contingency: number;
}

/** The values on the Assumptions sheet. Rates and shares are fractions (0.06 = 6%). */
export interface Inputs {
  price: number;
  /** share of the price */
  closingCosts: number;
  closingDate: Date;
  /** years */
  hold: number;
  /** maximum loan-to-value */
  ltv: number;
  /** underwriting interest rate */
  rate: number;
  // floating-rate debt only
  sofr: number;
  spread: number;
  capStrike: number;
  /** amortization, years */
  amort: number;
  /** interest-only period, months */
  io: number;
  /** lender's minimum debt service coverage and debt yield, for sizing the loan */
  targetDscr: number;
  targetDy: number;
  /** rent growth per year */
  growth: number;
  vacancy: number;
  /** share of operating expenses billed back to tenants */
  recoveries: number;
  /** expense growth per year */
  expGrowth: number;
  /** management fee, share of effective gross revenue */
  mgmt: number;
  /** capital reserve, $ per SF per year */
  reserve: number;
  exitCap: number;
  /** selling costs, share of the sale price */
  selling: number;
  /** discount rate for NPV */
  discount: number;
}

export interface BayviewConfig {
  tenants: Tenant[];
  capex: CapexProject[];
  /** optional Rent Roll columns */
  rentRoll: { credit: boolean; recovery: boolean };
  /** optional capital plan columns */
  capexCols: { category: boolean; status: boolean };
  /** a parking spaces column on Properties */
  propertiesParking: boolean;
  /** which optional sheets exist, and what two sheets are called */
  sheets: {
    saleComps: boolean;
    lenderQuotes: boolean;
    expirations: boolean;
    tenantCredit: boolean;
    capexName: string;
    sensName: string;
  };
  /** flat rent growth, or the broker's year-by-year schedule on Annual CF */
  growth: 'flat' | 'schedule';
  growthSchedule: number[];
  debt: 'fixed' | 'floating';
  /** the loan is the price times LTV, or the lower of that and a DSCR or debt-yield test */
  loanSizing: 'ltv' | 'dscr' | 'debtYield';
  /** the exit value capitalises year-11 NOI instead of year-10 */
  exitOnForwardNoi: boolean;
  /** the management fee is charged on collected rent instead of effective gross revenue */
  mgmtFeeOnCollected: boolean;
  /** the going-in cap rate is on total cost instead of the purchase price */
  goingInOnTotalCost: boolean;
  inputs: Inputs;
  /** typed numbers pasted over the monthly operating expense formulas (months 1..n) */
  hardcodeOpex?: number[];
  /** a typed number pasted over the year-1 interest formula on the annual cash flow */
  hardcodeInterestY1?: number;
  /** the investment-committee formatting: highlighted returns, two-decimal IRRs, navy year header */
  icFormatting: boolean;
  /** a Summary row with the rent rolling in the first three years (needs the expirations sheet) */
  summaryRollover: boolean;
  /** operating expenses, $ per SF per year, by building */
  propertyOpex: Record<Prop, number>;
}

export const PROPERTIES: Record<
  Prop,
  { name: string; city: string; built: number; sf: number; parking: number; alloc: number }
> = {
  BMP: {
    name: 'Bayview Medical Pavilion',
    city: 'San Francisco',
    built: 2004,
    sf: 72000,
    parking: 210,
    alloc: 0.46,
  },
  SCM: {
    name: 'Sutter Creek Medical Office',
    city: 'Roseville',
    built: 2011,
    sf: 54000,
    parking: 240,
    alloc: 0.29,
  },
  MHC: {
    name: 'Marina Health Center',
    city: 'San Francisco',
    built: 1998,
    sf: 38000,
    parking: 95,
    alloc: 0.25,
  },
};

/** The order of the buildings on every sheet. */
export const PROP_ORDER: Prop[] = ['BMP', 'SCM', 'MHC'];

const TENANT_NAMES: Record<Prop, string[]> = {
  BMP: [
    'Bayview Orthopedic Associates',
    'Pacific Dental Partners',
    'Golden Gate Dermatology',
    'Harbor Cardiology Group',
    'Sunset Pediatrics',
    'Northshore Imaging Center',
    'Coastal Women’s Health',
    'Presidio Eye Institute',
    'Embarcadero Physical Therapy',
    'Mission Bay Oncology',
    'Twin Peaks Family Medicine',
    'Russian Hill Allergy & Asthma',
    'Bayside Urgent Care',
    'Marin Sleep Center',
    'Union Square Plastic Surgery',
    'Sea Cliff Audiology',
    'Telegraph Hill Podiatry',
    'Lombard Behavioral Health',
  ],
  SCM: [
    'Sutter Creek Primary Care',
    'Delta Kidney Specialists',
    'Valley Endocrinology',
    'Riverbend Gastroenterology',
    'Oakmont Neurology',
    'Foothill Pain Management',
    'Cedar Grove Pharmacy',
    'Granite Bay Orthodontics',
    'Amador Vision Care',
    'Placer Hearing & Balance',
    'Gold Country Urology',
    'Sierra Wound Care',
    'Highland Chiropractic',
    'Pine Street Lab Services',
    'Folsom Sports Medicine',
    'Brookside Pulmonology',
    'Clearwater Rheumatology',
  ],
  MHC: [
    'Marina Health Primary Care',
    'Fort Mason Dental Group',
    'Crissy Field Physical Therapy',
    'Cow Hollow Dermatology',
    'Chestnut Street Pediatrics',
    'Palace Cardiology',
    'Bay Bridge Imaging',
    'Fillmore Women’s Clinic',
    'Lands End Ophthalmology',
    'Aquatic Park Orthopedics',
    'Golden Bay Infusion Center',
    'Pacific Heights Psychiatry',
    'Marina Medical Billing',
  ],
};

/** Rent per SF a tenant can pay in each building, low to high. */
const RENT_RANGE: Record<Prop, [number, number]> = { BMP: [46, 54], SCM: [36, 44], MHC: [48, 58] };
/** Average suite size, so each building lands at roughly 90% leased. */
const AVG_SF: Record<Prop, number> = { BMP: 3600, SCM: 2850, MHC: 2600 };
/** Drawn uniformly; the repeats make "Not rated" the most common, as on a real medical office rent roll. */
const CREDIT_RATINGS = [
  'Not rated',
  'Not rated',
  'Health system',
  'BBB',
  'BBB-',
  'A-',
  'Not rated',
  'Private practice',
];
const ANNUAL_BUMPS = [0.025, 0.03, 0.03, 0.035];
/** Share of medical office leases that are triple net. */
const NNN_SHARE = 0.72;

// 32-bit FNV-1a: turns a tenant name into a seed for its lease terms.
const FNV_OFFSET_BASIS = 2166136261;
const FNV_PRIME = 16777619;

function nameSeed(name: string): number {
  let hash = FNV_OFFSET_BASIS;
  for (let i = 0; i < name.length; i++) hash = Math.imul(hash ^ name.charCodeAt(i), FNV_PRIME);
  return hash >>> 0;
}

function recoveryType(random: () => number): string {
  if (random() < NNN_SHARE) return 'NNN';
  return random() < 0.5 ? 'Base year' : 'Modified gross';
}

/** A tenant with lease terms generated from its name (the same name always gets the same lease). */
export function makeTenant(name: string, prop: Prop, suite: string): Tenant {
  const random = seededRandom(nameSeed(name));
  const [lowRent, highRent] = RENT_RANGE[prop];
  // leases started between 2018 and 2025, for 7 to 14 years, on the first of a month
  const startYear = 2018 + Math.floor(random() * 8);
  const termYears = 7 + Math.floor(random() * 8);
  const startMonth = 1 + Math.floor(random() * 12);
  const end = utcDate(startYear + termYears, startMonth, 1);
  end.setUTCDate(end.getUTCDate() - 1);
  const recovery = recoveryType(random);
  const credit = CREDIT_RATINGS[Math.floor(random() * CREDIT_RATINGS.length)];
  // 45% to 155% of the building's average suite, in steps of 50 SF
  const sf = Math.round((AVG_SF[prop] * (0.45 + 1.1 * random())) / 50) * 50;
  const start = utcDate(startYear, startMonth, 1);
  // to the nearest quarter dollar
  const rent = Math.round((lowRent + random() * (highRent - lowRent)) * 4) / 4;
  const bump = ANNUAL_BUMPS[Math.floor(random() * ANNUAL_BUMPS.length)];
  return { name, prop, suite, recovery, credit, sf, start, end, rent, bump };
}

/** Six suites a floor, numbered 110 to 160, 210 to 260, and so on. */
const SUITES_PER_FLOOR = 6;

function initialTenants(): Tenant[] {
  const tenants: Tenant[] = [];
  for (const prop of PROP_ORDER) {
    TENANT_NAMES[prop].forEach((name, i) => {
      const floor = 1 + Math.floor(i / SUITES_PER_FLOOR);
      const suiteOnFloor = String(((i % SUITES_PER_FLOOR) + 1) * 10).padStart(2, '0');
      tenants.push(makeTenant(name, prop, `${floor}${suiteOnFloor}`));
    });
  }
  return tenants;
}

/** name, building, category, status, year from closing, budget, contingency */
const CAPEX_PROJECTS: Array<[string, Prop, string, string, number, number, number]> = [
  ['Roof replacement', 'BMP', 'Building envelope', 'Planned', 2, 1150000, 0.1],
  ['Chiller replacement', 'BMP', 'Mechanical', 'Planned', 3, 880000, 0.1],
  ['Lobby renovation', 'BMP', 'Common area', 'Bidding', 1, 420000, 0.15],
  ['Elevator modernization', 'BMP', 'Vertical transport', 'Planned', 4, 640000, 0.1],
  ['Parking deck repairs', 'BMP', 'Site', 'Planned', 6, 310000, 0.1],
  ['Restroom ADA upgrades', 'SCM', 'Life safety & ADA', 'Bidding', 1, 260000, 0.1],
  ['Parking lot resurfacing', 'SCM', 'Site', 'Planned', 2, 340000, 0.1],
  ['HVAC rooftop units', 'SCM', 'Mechanical', 'Planned', 5, 720000, 0.1],
  ['Exterior paint', 'SCM', 'Building envelope', 'Planned', 7, 190000, 0.1],
  ['Fire alarm panel', 'MHC', 'Life safety & ADA', 'In progress', 1, 150000, 0.05],
  ['Window sealant', 'MHC', 'Building envelope', 'Planned', 3, 230000, 0.1],
  ['Seismic retrofit study', 'MHC', 'Structural', 'Planned', 2, 120000, 0.2],
  ['Boiler replacement', 'MHC', 'Mechanical', 'Planned', 6, 410000, 0.1],
  ['Tenant corridor refresh', 'MHC', 'Common area', 'Planned', 8, 260000, 0.1],
  ['Building automation upgrade', 'BMP', 'Mechanical', 'Planned', 9, 380000, 0.1],
];

/** The model as presented to the investment committee. */
export function baseConfig(): BayviewConfig {
  return {
    tenants: initialTenants(),
    capex: CAPEX_PROJECTS.map(([name, prop, category, status, year, budget, contingency]) => ({
      name,
      prop,
      category,
      status,
      year,
      budget,
      contingency,
    })),
    rentRoll: { credit: false, recovery: true },
    capexCols: { category: true, status: false },
    propertiesParking: false,
    sheets: {
      saleComps: true,
      lenderQuotes: true,
      expirations: false,
      tenantCredit: false,
      capexName: 'Capex',
      sensName: 'Sensitivity',
    },
    growth: 'flat',
    growthSchedule: [0.03, 0.04, 0.0375, 0.035, 0.0325, 0.03, 0.03, 0.03, 0.0275, 0.0275],
    debt: 'fixed',
    loanSizing: 'ltv',
    exitOnForwardNoi: false,
    mgmtFeeOnCollected: false,
    goingInOnTotalCost: false,
    inputs: {
      price: 84500000,
      closingCosts: 0.0175,
      closingDate: utcDate(2027, 3, 31),
      hold: 10,
      ltv: 0.6,
      rate: 0.0615,
      sofr: 0.0385,
      spread: 0.0225,
      capStrike: 0.045,
      amort: 30,
      io: 24,
      targetDscr: 1.3,
      targetDy: 0.09,
      growth: 0.03,
      vacancy: 0.06,
      recoveries: 0.72,
      expGrowth: 0.03,
      mgmt: 0.03,
      reserve: 0.3,
      exitCap: 0.0625,
      selling: 0.015,
      discount: 0.085,
    },
    icFormatting: false,
    summaryRollover: false,
    propertyOpex: { BMP: 15.5, SCM: 13.25, MHC: 14.75 },
  };
}

/** A copy that a scenario can change without touching the version it started from. */
export function cloneBayview(config: BayviewConfig): BayviewConfig {
  return {
    ...config,
    tenants: config.tenants.map((tenant) => ({ ...tenant })),
    capex: config.capex.map((project) => ({ ...project })),
    rentRoll: { ...config.rentRoll },
    capexCols: { ...config.capexCols },
    sheets: { ...config.sheets },
    growthSchedule: [...config.growthSchedule],
    inputs: { ...config.inputs },
    propertyOpex: { ...config.propertyOpex },
    hardcodeOpex: config.hardcodeOpex ? [...config.hardcodeOpex] : undefined,
  };
}
