/**
 * The seeded change requests for the Bayview and Fund II workspaces, written
 * as config transformations so the seed, the dev checks and the unit tests all
 * build exactly the same workbook versions.
 */
import { clone, makeTenant, type BayviewConfig, type Tenant } from './bayview';
import { cloneFund, type FundConfig } from './fund';

const withTenant = (c: BayviewConfig, t: Tenant) => { c.tenants.push(t); };
const dropTenant = (c: BayviewConfig, name: string) => {
  const i = c.tenants.findIndex((t) => t.name === name);
  if (i < 0) throw new Error(`No tenant ${name}`);
  c.tenants.splice(i, 1);
};
const setRent = (c: BayviewConfig, name: string, rent: number) => {
  const t = c.tenants.find((x) => x.name === name);
  if (!t) throw new Error(`No tenant ${name}`);
  t.rent = rent;
};

export const bayview = {
  /** March estoppels: three new leases inside the rent roll, two move-outs, four rent corrections */
  estoppels(c0: BayviewConfig) {
    const c = clone(c0);
    withTenant(c, makeTenant('Bayview Vascular Institute', 'BMP', '215'));
    withTenant(c, makeTenant('Sutter Creek Dialysis', 'SCM', '125'));
    withTenant(c, makeTenant('Marina Spine Center', 'MHC', '135'));
    dropTenant(c, 'Sea Cliff Audiology');
    dropTenant(c, 'Pine Street Lab Services');
    setRent(c, 'Harbor Cardiology Group', 51.5);
    setRent(c, 'Valley Endocrinology', 41.25);
    setRent(c, 'Palace Cardiology', 55);
    setRent(c, 'Oakmont Neurology', 39.75);
    return c;
  },
  /** remove the broker's comps sheet; rename Capex to Capital Plan */
  tidy(c0: BayviewConfig) {
    const c = clone(c0);
    c.sheets.saleComps = false;
    c.sheets.capexName = 'Capital Plan';
    return c;
  },
  /** floating-rate debt: new inputs on Assumptions, interest formula on all 120 months, DSCR-constrained loan sizing */
  floating(c0: BayviewConfig) {
    const c = clone(c0);
    c.debt = 'floating';
    c.loanSizing = 'dscr';
    c.inputs.rate = 0.06;
    return c;
  },
  /** broker's year-by-year rent growth: two rows inserted on Annual CF, monthly rent formula changed across all 120 months */
  growthSchedule(c0: BayviewConfig) {
    const c = clone(c0);
    c.growth = 'schedule';
    return c;
  },
  /** one formula: the exit value capitalises forward (year 11) NOI */
  exitFix(c0: BayviewConfig) {
    const c = clone(c0);
    c.exitOnForwardNoi = true;
    return c;
  },
  /** the property manager's 2027 opex budget pasted over twelve monthly formulas */
  hardcodeOpex(c0: BayviewConfig) {
    const c = clone(c0);
    c.hardcodeOpex = [-198400, -196900, -201300, -199800, -203600, -212900, -224100, -226700, -207300, -201900, -194200, -193800];
    c.inputs.mgmt = 0.0275;
    return c;
  },
  /** presentation only: number formats, bold and fills */
  formatting(c0: BayviewConfig) {
    const c = clone(c0);
    c.icFormatting = true;
    return c;
  },
  /** rent roll: insert a credit rating column, delete the recovery type column */
  creditColumn(c0: BayviewConfig) {
    const c = clone(c0);
    c.rentRoll = { credit: true, recovery: false };
    return c;
  },
  /** a new lease expiration sheet, and a summary row that reads from it */
  expirations(c0: BayviewConfig) {
    const c = clone(c0);
    c.sheets.expirations = true;
    c.summaryRollover = true;
    return c;
  },
  /** every kind of change at once */
  everything(c0: BayviewConfig) {
    const c = clone(c0);
    // inputs
    c.inputs.vacancy = 0.055;
    c.inputs.exitCap = 0.06;
    setRent(c, 'Golden Gate Dermatology', 52.75);
    // formulas: one cell, and one row of 120 cells
    c.goingInOnTotalCost = true;
    c.mgmtFeeOnCollected = true;
    // a typed number over a formula
    c.hardcodeInterestY1 = -3050000;
    // formatting
    c.icFormatting = true;
    // rows inserted and deleted
    withTenant(c, makeTenant('Embarcadero Hand Surgery', 'BMP', '225'));
    withTenant(c, makeTenant('Riverbend Imaging', 'SCM', '235'));
    dropTenant(c, 'Lombard Behavioral Health');
    // columns inserted and deleted
    c.propertiesParking = true;
    c.capexCols = { category: false, status: c.capexCols.status };
    // sheets added, removed, renamed
    c.sheets.tenantCredit = true;
    c.sheets.lenderQuotes = false;
    c.sheets.sensName = 'Sensitivities';
    return c;
  },
  /** started from the IC version; conflicts with what Main did since */
  lenderTermSheet(c0: BayviewConfig) {
    const c = clone(c0);
    c.loanSizing = 'debtYield';
    c.inputs.rate = 0.0595;
    setRent(c, 'Pine Street Lab Services', 38.5);
    const roof = c.capex.find((p) => p.name === 'Roof replacement')!;
    roof.budget = 1320000;
    return c;
  },
};

export const fund = {
  /** a month of actuals: input changes and their recalculated effects */
  september(c0: FundConfig) { const c = cloneFund(c0); c.actualMonths = 9; return c; },
  /** October actuals, and the forecast formula switched to an annualised run-rate on every property */
  octoberReforecast(c0: FundConfig) { const c = cloneFund(c0); c.actualMonths = 10; c.forecast = 'runRate'; return c; },
  /** a new property row inside the summed range, and a new sheet it reads from */
  lakeside(c0: FundConfig) {
    const c = cloneFund(c0);
    c.acquisitionSheet = true;
    c.properties.splice(3, 0, { name: 'Lakeside Plaza', market: 'Oakland', sf: 96000, budgetNoi: 550000, drift: 1.0, priorYear: 0, linkedSheet: 'Lakeside Plaza' });
    return c;
  },
  /** a column inserted and a column deleted */
  boardLayout(c0: FundConfig) { const c = cloneFund(c0); c.cols = { priorYear: false, q4Forecast: true }; return c; },
};
