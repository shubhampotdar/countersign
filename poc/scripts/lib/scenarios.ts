/**
 * The seeded change requests for the Bayview and Fund II workspaces, written
 * as config transformations so the seed, the dev checks and the unit tests all
 * build exactly the same workbook versions. Each takes the version it starts
 * from and returns a changed copy.
 */
import { cloneBayview, makeTenant, type BayviewConfig } from './bayview';
import { cloneFund, type FundConfig } from './fund';

function removeTenant(config: BayviewConfig, name: string): void {
  const index = config.tenants.findIndex((tenant) => tenant.name === name);
  if (index < 0) throw new Error(`No tenant ${name}`);
  config.tenants.splice(index, 1);
}

function setRent(config: BayviewConfig, name: string, rent: number): void {
  const tenant = config.tenants.find((candidate) => candidate.name === name);
  if (!tenant) throw new Error(`No tenant ${name}`);
  tenant.rent = rent;
}

function setCapexBudget(config: BayviewConfig, name: string, budget: number): void {
  const project = config.capex.find((candidate) => candidate.name === name);
  if (!project) throw new Error(`No capital project ${name}`);
  project.budget = budget;
}

type BayviewScenario = (from: BayviewConfig) => BayviewConfig;
type FundScenario = (from: FundConfig) => FundConfig;

export const bayview = {
  /** March estoppels: three new leases inside the rent roll, two move-outs, four rent corrections */
  estoppels(from: BayviewConfig): BayviewConfig {
    const next = cloneBayview(from);
    next.tenants.push(makeTenant('Bayview Vascular Institute', 'BMP', '215'));
    next.tenants.push(makeTenant('Sutter Creek Dialysis', 'SCM', '125'));
    next.tenants.push(makeTenant('Marina Spine Center', 'MHC', '135'));
    removeTenant(next, 'Sea Cliff Audiology');
    removeTenant(next, 'Pine Street Lab Services');
    setRent(next, 'Harbor Cardiology Group', 51.5);
    setRent(next, 'Valley Endocrinology', 41.25);
    setRent(next, 'Palace Cardiology', 55);
    setRent(next, 'Oakmont Neurology', 39.75);
    return next;
  },
  /** remove the broker's comps sheet; rename Capex to Capital Plan */
  tidy(from: BayviewConfig): BayviewConfig {
    const next = cloneBayview(from);
    next.sheets.saleComps = false;
    next.sheets.capexName = 'Capital Plan';
    return next;
  },
  /** floating-rate debt: new inputs on Assumptions, interest formula on all 120 months, DSCR-constrained loan sizing */
  floating(from: BayviewConfig): BayviewConfig {
    const next = cloneBayview(from);
    next.debt = 'floating';
    next.loanSizing = 'dscr';
    next.inputs.rate = 0.06;
    return next;
  },
  /** broker's year-by-year rent growth: two rows inserted on Annual CF, monthly rent formula changed across all 120 months */
  growthSchedule(from: BayviewConfig): BayviewConfig {
    const next = cloneBayview(from);
    next.growth = 'schedule';
    return next;
  },
  /** one formula: the exit value capitalises forward (year 11) NOI */
  exitFix(from: BayviewConfig): BayviewConfig {
    const next = cloneBayview(from);
    next.exitOnForwardNoi = true;
    return next;
  },
  /** the property manager's 2027 opex budget pasted over twelve monthly formulas */
  hardcodeOpex(from: BayviewConfig): BayviewConfig {
    const next = cloneBayview(from);
    next.hardcodeOpex = [
      -198400, -196900, -201300, -199800, -203600, -212900, -224100, -226700, -207300, -201900,
      -194200, -193800,
    ];
    next.inputs.mgmt = 0.0275;
    return next;
  },
  /** presentation only: number formats, bold and fills */
  formatting(from: BayviewConfig): BayviewConfig {
    const next = cloneBayview(from);
    next.icFormatting = true;
    return next;
  },
  /** rent roll: insert a credit rating column, delete the recovery type column */
  creditColumn(from: BayviewConfig): BayviewConfig {
    const next = cloneBayview(from);
    next.rentRoll = { credit: true, recovery: false };
    return next;
  },
  /** a new lease expiration sheet, and a summary row that reads from it */
  expirations(from: BayviewConfig): BayviewConfig {
    const next = cloneBayview(from);
    next.sheets.expirations = true;
    next.summaryRollover = true;
    return next;
  },
  /** every kind of change at once */
  everything(from: BayviewConfig): BayviewConfig {
    const next = cloneBayview(from);
    // inputs
    next.inputs.vacancy = 0.055;
    next.inputs.exitCap = 0.06;
    setRent(next, 'Golden Gate Dermatology', 52.75);
    // formulas: one cell, and one row of 120 cells
    next.goingInOnTotalCost = true;
    next.mgmtFeeOnCollected = true;
    // a typed number over a formula
    next.hardcodeInterestY1 = -3050000;
    // formatting
    next.icFormatting = true;
    // rows inserted and deleted
    next.tenants.push(makeTenant('Embarcadero Hand Surgery', 'BMP', '225'));
    next.tenants.push(makeTenant('Riverbend Imaging', 'SCM', '235'));
    removeTenant(next, 'Lombard Behavioral Health');
    // columns inserted and deleted
    next.propertiesParking = true;
    next.capexCols = { category: false, status: next.capexCols.status };
    // sheets added, removed, renamed
    next.sheets.tenantCredit = true;
    next.sheets.lenderQuotes = false;
    next.sheets.sensName = 'Sensitivities';
    return next;
  },
  /** started from the IC version; conflicts with what Main did since */
  lenderTermSheet(from: BayviewConfig): BayviewConfig {
    const next = cloneBayview(from);
    next.loanSizing = 'debtYield';
    next.inputs.rate = 0.0595;
    setRent(next, 'Pine Street Lab Services', 38.5);
    setCapexBudget(next, 'Roof replacement', 1320000);
    return next;
  },
} satisfies Record<string, BayviewScenario>;

export const fund = {
  /** a month of actuals: input changes and their recalculated effects */
  september(from: FundConfig): FundConfig {
    const next = cloneFund(from);
    next.actualMonths = 9;
    return next;
  },
  /** October actuals, and the forecast formula switched to an annualised run-rate on every property */
  octoberReforecast(from: FundConfig): FundConfig {
    const next = cloneFund(from);
    next.actualMonths = 10;
    next.forecast = 'runRate';
    return next;
  },
  /** a new property row inside the summed range, and a new sheet it reads from */
  lakeside(from: FundConfig): FundConfig {
    const next = cloneFund(from);
    next.acquisitionSheet = true;
    // fourth in the table, so the row lands inside the range the fund totals sum
    next.properties.splice(3, 0, {
      name: 'Lakeside Plaza',
      market: 'Oakland',
      sf: 96000,
      budgetNoi: 550000,
      drift: 1.0,
      priorYear: 0,
      linkedSheet: 'Lakeside Plaza',
    });
    return next;
  },
  /** a column inserted and a column deleted */
  boardLayout(from: FundConfig): FundConfig {
    const next = cloneFund(from);
    next.cols = { priorYear: false, q4Forecast: true };
    return next;
  },
} satisfies Record<string, FundScenario>;
