/**
 * The files of the first demo workspace, built from code: the 120 Harbor Way acquisition model
 * (.xlsx, with genuine formulas and a native chart) and the Suite 410 office lease (.docx).
 */
import ExcelJS from 'exceljs';
import { addChartToXlsx } from './lib/xlsx-chart';
import { buildWordDocument, type Para } from './lib/word';
import {
  DATE,
  GREY_TEXT,
  MULT,
  NUM,
  PCT1,
  PCT2,
  USD,
  USD2,
  calculatedXlsx,
  header,
  putAt,
  section,
  title,
  totalRow,
  utcDate,
} from './lib/xl';

/** Coverage below this is flagged red on the cash flow, as an analyst would. */
const THIN_DSCR = '1.25';
const YEAR_HEADING = '"Year "0';

function addAssumptions(wb: ExcelJS.Workbook): void {
  const ws = wb.addWorksheet('Assumptions', { views: [{ state: 'frozen', ySplit: 2 }] });
  ws.columns = [{ width: 34 }, { width: 16 }, { width: 30 }];
  title(
    ws,
    '120 Harbor Way — Acquisition Model',
    'Assumptions · USD · blue = input, black = formula',
  );
  section(ws, 4, 'Acquisition', 3);
  putAt(ws, 'A5', 'Purchase price');
  putAt(ws, 'B5', 24500000, { fmt: USD, input: true });
  putAt(ws, 'A6', 'Closing costs');
  putAt(ws, 'B6', 0.02, { fmt: PCT1, input: true });
  putAt(ws, 'C6', 'of purchase price');
  putAt(ws, 'A7', 'Closing date');
  putAt(ws, 'B7', utcDate(2027, 1, 29), { fmt: DATE, input: true });
  putAt(ws, 'A8', 'Hold period (years)');
  putAt(ws, 'B8', 5, { fmt: '0', input: true });
  section(ws, 10, 'Financing', 3);
  putAt(ws, 'A11', 'Loan-to-value');
  putAt(ws, 'B11', 0.6, { fmt: PCT1, input: true });
  putAt(ws, 'A12', 'Loan amount');
  putAt(ws, 'B12', '=B5*B11', { fmt: USD });
  putAt(ws, 'A13', 'Interest rate');
  putAt(ws, 'B13', 0.065, { fmt: PCT2, input: true });
  putAt(ws, 'C13', 'fixed, monthly payments');
  putAt(ws, 'A14', 'Amortization (years)');
  putAt(ws, 'B14', 30, { fmt: '0', input: true });
  putAt(ws, 'A15', 'Annual debt service');
  putAt(ws, 'B15', '=-PMT(B13/12,B14*12,B12)*12', { fmt: USD });
  section(ws, 17, 'Operations', 3);
  putAt(ws, 'A18', 'Rent growth');
  putAt(ws, 'B18', 0.03, { fmt: PCT1, input: true });
  putAt(ws, 'C18', 'per year');
  putAt(ws, 'A19', 'Vacancy & credit loss');
  putAt(ws, 'B19', 0.07, { fmt: PCT1, input: true });
  putAt(ws, 'C19', 'of gross potential rent');
  putAt(ws, 'A20', 'Operating expenses ($/SF)');
  putAt(ws, 'B20', 11, { fmt: USD2, input: true });
  putAt(ws, 'C20', 'per rentable SF, year 1');
  putAt(ws, 'A21', 'Expense growth');
  putAt(ws, 'B21', 0.025, { fmt: PCT1, input: true });
  putAt(ws, 'C21', 'per year');
  putAt(ws, 'A22', 'Management fee');
  putAt(ws, 'B22', 0.03, { fmt: PCT1, input: true });
  putAt(ws, 'C22', 'of effective gross income');
  putAt(ws, 'A23', 'Capital reserve ($/SF)');
  putAt(ws, 'B23', 0.35, { fmt: USD2, input: true });
  putAt(ws, 'C23', 'per rentable SF per year');
  section(ws, 25, 'Exit', 3);
  putAt(ws, 'A26', 'Exit cap rate');
  putAt(ws, 'B26', 0.0625, { fmt: PCT2, input: true });
  putAt(ws, 'A27', 'Selling costs');
  putAt(ws, 'B27', 0.015, { fmt: PCT1, input: true });
  putAt(ws, 'C27', 'of gross sale price');
  putAt(ws, 'A28', 'Discount rate');
  putAt(ws, 'B28', 0.09, { fmt: PCT1, input: true });
  putAt(ws, 'C28', 'for NPV');
  section(ws, 30, 'Sources & Uses', 3);
  putAt(ws, 'A31', 'Purchase price');
  putAt(ws, 'B31', '=B5', { fmt: USD });
  putAt(ws, 'A32', 'Closing costs');
  putAt(ws, 'B32', '=B5*B6', { fmt: USD });
  putAt(ws, 'A33', 'Total uses');
  putAt(ws, 'B33', '=B31+B32', { fmt: USD });
  totalRow(ws, 33, 2);
  putAt(ws, 'A34', 'Senior loan');
  putAt(ws, 'B34', '=B12', { fmt: USD });
  putAt(ws, 'A35', 'Sponsor equity');
  putAt(ws, 'B35', '=B33-B34', { fmt: USD });
  putAt(ws, 'A36', 'Total sources');
  putAt(ws, 'B36', '=B34+B35', { fmt: USD });
  totalRow(ws, 36, 2);
  putAt(ws, 'A37', 'Sources less uses (check)', { italic: true, color: GREY_TEXT });
  putAt(ws, 'B37', '=B36-B33', { fmt: USD });
}

/** name, suite, leased SF, lease start, lease end, rent per SF */
type Lease = [string, string, number, Date, Date, number];

const LEASES: Lease[] = [
  ['Harborview Pediatrics', '100', 9800, utcDate(2021, 6, 1), utcDate(2031, 5, 31), 48.0],
  ['Coastal Title Co.', '120', 4200, utcDate(2022, 1, 1), utcDate(2027, 12, 31), 44.5],
  ['Northwind Logistics', '200', 12500, utcDate(2019, 9, 1), utcDate(2028, 8, 31), 41.75],
  ['Meridian Wealth Partners', '300', 8600, utcDate(2020, 4, 1), utcDate(2027, 3, 31), 45.0],
  ['Bayside Physical Therapy', '310', 5400, utcDate(2023, 2, 1), utcDate(2030, 1, 31), 47.0],
  ['Pinecrest Software', '400', 11200, utcDate(2022, 7, 1), utcDate(2029, 6, 30), 43.25],
  ['Lumen Architecture', '420', 3900, utcDate(2024, 5, 1), utcDate(2029, 4, 30), 46.0],
];

function addRentRoll(wb: ExcelJS.Workbook): void {
  const ws = wb.addWorksheet('Rent Roll', { views: [{ state: 'frozen', ySplit: 3 }] });
  ws.columns = [
    { width: 28 },
    { width: 8 },
    { width: 12 },
    { width: 14 },
    { width: 14 },
    { width: 14 },
    { width: 15 },
    { width: 11 },
  ];
  title(ws, 'Rent Roll — 120 Harbor Way', 'In-place leases as of the closing date');
  header(ws, 3, [
    'Tenant',
    'Suite',
    'Leased SF',
    'Lease start',
    'Lease end',
    'Rent ($/SF)',
    'Annual rent',
    '% of rent',
  ]);
  LEASES.forEach(([tenant, suite, sf, start, end, rent], i) => {
    const row = 4 + i;
    putAt(ws, `A${row}`, tenant, { input: true });
    putAt(ws, `B${row}`, suite, { input: true, align: 'right' });
    putAt(ws, `C${row}`, sf, { fmt: NUM, input: true });
    putAt(ws, `D${row}`, start, { fmt: DATE, input: true });
    putAt(ws, `E${row}`, end, { fmt: DATE, input: true });
    putAt(ws, `F${row}`, rent, { fmt: USD2, input: true });
    putAt(ws, `G${row}`, `=C${row}*F${row}`, { fmt: USD });
    putAt(ws, `H${row}`, `=G${row}/$G$11`, { fmt: PCT1 });
  });
  putAt(ws, 'A11', 'Total / weighted average');
  putAt(ws, 'C11', '=SUM(C4:C10)', { fmt: NUM });
  putAt(ws, 'F11', '=IFERROR(G11/C11,0)', { fmt: USD2 });
  putAt(ws, 'G11', '=SUM(G4:G10)', { fmt: USD });
  putAt(ws, 'H11', '=SUM(H4:H10)', { fmt: PCT1 });
  totalRow(ws, 11, 8);
  putAt(ws, 'A13', 'Rentable area (SF)');
  putAt(ws, 'C13', 62000, { fmt: NUM, input: true });
  putAt(ws, 'A14', 'Occupancy');
  putAt(ws, 'C14', '=C11/C13', { fmt: PCT1 });
  putAt(ws, 'A15', 'Vacant SF');
  putAt(ws, 'C15', '=C13-C11', { fmt: NUM });
}

/** The five projection years, columns B to F. */
const YEAR_COLUMNS = ['B', 'C', 'D', 'E', 'F'];

/** row, label, formula for a year column, and whether it is a total */
type CashFlowLine = [number, string, (col: string) => string, 'total'?];

const CASH_FLOW_LINES: CashFlowLine[] = [
  [6, 'Gross potential rent', (col) => `='Rent Roll'!$G$11*(1+Assumptions!$B$18)^(${col}$3-1)`],
  [7, 'Vacancy & credit loss', (col) => `=-${col}6*Assumptions!$B$19`],
  [8, 'Effective gross income', (col) => `=${col}6+${col}7`, 'total'],
  [
    10,
    'Operating expenses',
    (col) => `=-Assumptions!$B$20*'Rent Roll'!$C$13*(1+Assumptions!$B$21)^(${col}$3-1)`,
  ],
  [11, 'Management fee', (col) => `=-${col}8*Assumptions!$B$22`],
  [12, 'Total operating expenses', (col) => `=${col}10+${col}11`, 'total'],
  [14, 'Net operating income', (col) => `=${col}8+${col}12`, 'total'],
  [15, 'Capital reserves', () => `=-Assumptions!$B$23*'Rent Roll'!$C$13`],
  [16, 'Cash flow before debt service', (col) => `=${col}14+${col}15`, 'total'],
  [17, 'Debt service', () => `=-Assumptions!$B$15`],
  [18, 'Cash flow after debt service', (col) => `=${col}16+${col}17`, 'total'],
];

function addCashFlow(wb: ExcelJS.Workbook): void {
  const ws = wb.addWorksheet('Cash Flow', { views: [{ state: 'frozen', xSplit: 1, ySplit: 4 }] });
  ws.columns = [
    { width: 34 },
    { width: 14 },
    { width: 14 },
    { width: 14 },
    { width: 14 },
    { width: 14 },
  ];
  title(ws, 'Annual Cash Flow', 'Years from closing');
  putAt(ws, 'A3', 'Year', { bold: true });
  putAt(ws, 'A4', 'Year ending');
  YEAR_COLUMNS.forEach((col, i) => {
    putAt(ws, `${col}3`, i + 1, { fmt: YEAR_HEADING, bold: true, align: 'right' });
    putAt(ws, `${col}4`, `=YEAR(Assumptions!$B$7)+${col}3`, { fmt: '0' });
  });
  for (const [row, label, formula, kind] of CASH_FLOW_LINES) {
    putAt(ws, `A${row}`, label);
    for (const col of YEAR_COLUMNS) putAt(ws, `${col}${row}`, formula(col), { fmt: USD });
    if (kind === 'total') totalRow(ws, row, 6);
  }
  putAt(ws, 'A20', 'Debt service coverage');
  for (const col of YEAR_COLUMNS) putAt(ws, `${col}20`, `=${col}14/-${col}17`, { fmt: MULT });
  ws.addConditionalFormatting({
    ref: 'B20:F20',
    rules: [
      {
        type: 'cellIs',
        operator: 'lessThan',
        priority: 1,
        formulae: [THIN_DSCR],
        style: {
          font: { color: { argb: 'FF9C0006' }, bold: true },
          fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFFC7CE' } },
        },
      },
    ],
  });
  putAt(ws, 'A22', 'Chart: NOI and cash flow after debt service (below)', {
    italic: true,
    color: GREY_TEXT,
  });
}

function addReturns(wb: ExcelJS.Workbook): void {
  const ws = wb.addWorksheet('Returns');
  ws.columns = [
    { width: 34 },
    { width: 14 },
    { width: 14 },
    { width: 14 },
    { width: 14 },
    { width: 14 },
    { width: 14 },
  ];
  title(ws, 'Levered Returns', 'Equity cash flows, exit at end of hold');
  // year 0 (closing) in B through year 5 in G
  const returnColumns = ['B', 'C', 'D', 'E', 'F', 'G'];
  putAt(ws, 'A3', 'Year', { bold: true });
  returnColumns.forEach((col, year) => {
    putAt(ws, `${col}3`, year, { fmt: YEAR_HEADING, bold: true, align: 'right' });
  });
  putAt(ws, 'A4', 'Equity investment');
  putAt(ws, 'B4', '=-Assumptions!B35', { fmt: USD });
  putAt(ws, 'A5', 'Cash flow after debt service');
  returnColumns.slice(1).forEach((col, i) => {
    putAt(ws, `${col}5`, `='Cash Flow'!${YEAR_COLUMNS[i]}18`, { fmt: USD });
  });
  putAt(ws, 'A6', 'Gross sale price');
  putAt(ws, 'G6', "='Cash Flow'!F14*(1+Assumptions!B18)/Assumptions!B26", { fmt: USD });
  putAt(ws, 'A7', 'Selling costs');
  putAt(ws, 'G7', '=-G6*Assumptions!B27', { fmt: USD });
  putAt(ws, 'A8', 'Loan repayment');
  putAt(ws, 'G8', '=FV(Assumptions!B13/12,Assumptions!B8*12,-Assumptions!B15/12,Assumptions!B12)', {
    fmt: USD,
  });
  putAt(ws, 'A9', 'Levered cash flow');
  for (const col of returnColumns) putAt(ws, `${col}9`, `=SUM(${col}4:${col}8)`, { fmt: USD });
  totalRow(ws, 9, 7);
  putAt(ws, 'A11', 'Levered IRR');
  putAt(ws, 'B11', '=IRR(B9:G9)', { fmt: PCT1, bold: true });
  putAt(ws, 'A12', 'NPV at discount rate');
  putAt(ws, 'B12', '=NPV(Assumptions!B28,C9:G9)+B9', { fmt: USD });
  putAt(ws, 'A13', 'Equity multiple');
  putAt(ws, 'B13', '=SUM(C9:G9)/-B9', { fmt: MULT });
  putAt(ws, 'A14', 'Average cash-on-cash');
  putAt(ws, 'B14', '=AVERAGE(C5:G5)/-B4', { fmt: PCT1 });
}

export async function buildModel(): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Harbor Way Partners';
  wb.created = new Date('2026-11-10T09:00:00Z');
  addAssumptions(wb);
  addRentRoll(wb);
  addCashFlow(wb);
  addReturns(wb);
  return addChartToXlsx(await calculatedXlsx(wb), {
    sheet: 'Cash Flow',
    title: 'Net operating income and cash flow after debt service',
    categories: "'Cash Flow'!$B$4:$F$4",
    series: [
      { name: 'Net operating income', values: "'Cash Flow'!$B$14:$F$14" },
      { name: 'Cash flow after debt service', values: "'Cash Flow'!$B$18:$F$18" },
    ],
    from: { col: 0, row: 22 },
    to: { col: 6, row: 40 },
    numFmt: '"$"#,##0',
  });
}

/** The landlord's first draft of the Suite 410 lease. */
const LEASE_PARAGRAPHS: Para[] = [
  ['title', 'OFFICE LEASE'],
  ['sub', '120 Harbor Way, Suite 410'],
  [
    'p',
    'This Office Lease (this “Lease”) is made as of November 20, 2026 (the “Effective Date”) between Harbor Way Owner LLC, a Delaware limited liability company (“Landlord”), and Brightline Dental Group, P.C., a California professional corporation (“Tenant”).',
  ],
  ['h', '1. Premises'],
  [
    'p',
    'Landlord leases to Tenant, and Tenant leases from Landlord, approximately 2,150 rentable square feet on the fourth floor of the building located at 120 Harbor Way (the “Building”), known as Suite 410 and shown on Exhibit A (the “Premises”).',
  ],
  ['h', '2. Term'],
  [
    'p',
    'The term of this Lease begins on January 1, 2027 (the “Commencement Date”) and ends on December 31, 2031, unless terminated earlier as provided in this Lease (the “Term”).',
  ],
  [
    'p',
    'Early access. Tenant may enter the Premises up to thirty (30) days before the Commencement Date to install furniture, equipment and cabling, provided that Tenant has delivered the insurance certificates required by Section 8.',
  ],
  [
    'p',
    'Renewal option. Tenant has one option to extend the Term for five (5) years at 95% of the then fair market rent, exercisable by written notice given at least nine (9) months before the end of the Term.',
  ],
  ['h', '3. Base Rent'],
  [
    'p',
    'Tenant shall pay annual base rent of $52.00 per rentable square foot, payable in equal monthly installments in advance on the first day of each month. Base rent increases by three percent (3%) on each anniversary of the Commencement Date.',
  ],
  [
    'p',
    'Base rent for the first two (2) months of the Term is abated, provided Tenant is not in default under Section 9.',
  ],
  ['h', '4. Operating Expenses'],
  [
    'p',
    'Tenant shall pay its proportionate share (3.47%) of operating expenses in excess of operating expenses for calendar year 2027 (the “Base Year”). Controllable operating expenses may not increase by more than five percent (5%) per year on a cumulative basis.',
  ],
  ['h', '5. Use'],
  [
    'p',
    'Tenant shall use the Premises only for a dental practice and related administrative offices, and for no other purpose without Landlord’s prior written consent.',
  ],
  ['h', '6. Tenant Improvements'],
  [
    'p',
    'Landlord shall provide a tenant improvement allowance of $55.00 per rentable square foot for the initial build-out of the Premises, to be disbursed against invoices and lien waivers. Any unused allowance remaining twelve (12) months after the Commencement Date is forfeited.',
  ],
  ['h', '7. Assignment and Subletting'],
  [
    'p',
    'Tenant shall not assign this Lease or sublet any part of the Premises without Landlord’s prior written consent, which Landlord shall not unreasonably withhold, condition or delay.',
  ],
  ['h', '8. Insurance'],
  [
    'p',
    'Tenant shall maintain commercial general liability insurance with limits of not less than $2,000,000 per occurrence, professional liability insurance customary for a dental practice, and property insurance covering Tenant’s equipment and improvements at full replacement cost.',
  ],
  ['h', '9. Default'],
  [
    'p',
    'Each of the following is an event of default: (a) Tenant fails to pay rent within five (5) days after written notice that it is due; or (b) Tenant fails to perform any other obligation within thirty (30) days after written notice, or such longer period as is reasonably necessary if the failure cannot be cured within thirty days and Tenant diligently pursues the cure.',
  ],
  ['h', '10. Notices'],
  [
    'p',
    'Notices must be in writing and delivered by hand, by nationally recognized overnight courier, or by email with a copy by courier, to Landlord at 500 Bay Street, Suite 1200, San Francisco, CA 94133, Attention: Asset Manager, and to Tenant at the Premises.',
  ],
  ['h', '11. Miscellaneous'],
  [
    'p',
    'This Lease is governed by the laws of the State of California. This Lease, including its exhibits, is the entire agreement of the parties and may be amended only in a writing signed by both parties.',
  ],
];

export function buildLease(): Promise<Buffer> {
  return buildWordDocument(LEASE_PARAGRAPHS, {
    creator: 'Harbor Way Owner LLC',
    title: 'Office Lease — Suite 410',
  });
}
