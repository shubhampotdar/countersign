/**
 * Builds the seed files from code: a real-estate acquisition model (.xlsx) with
 * genuine formulas, and an office lease (.docx).
 */
import ExcelJS from 'exceljs';
import {
  AlignmentType, Document, HeadingLevel, Packer, Paragraph, TextRun,
} from 'docx';
import { recalcXlsx } from '../src/engine/xlsx/write';
import { addChartToXlsx } from './lib/xlsx-chart';

const NAVY = 'FF1F2A44';
const INPUT_BLUE = 'FF1F4FD1';
const SECTION_FILL = 'FFEFF2F7';
const USD = '"$"#,##0_);("$"#,##0)';
const USD2 = '"$"#,##0.00_);("$"#,##0.00)';
const PCT1 = '0.0%';
const PCT2 = '0.00%';
const MULT = '0.00"x"';
const SF = '#,##0';
const DATE = 'mmm d, yyyy';

type V = string | number | Date | null;

function put(ws: ExcelJS.Worksheet, addr: string, v: V, opts: { fmt?: string; input?: boolean; bold?: boolean } = {}) {
  const c = ws.getCell(addr);
  if (typeof v === 'string' && v.startsWith('=')) c.value = { formula: v.slice(1) } as ExcelJS.CellFormulaValue;
  else c.value = v;
  if (opts.fmt) c.numFmt = opts.fmt;
  if (opts.input) c.font = { color: { argb: INPUT_BLUE } };
  if (opts.bold) c.font = { ...(c.font ?? {}), bold: true };
}

function title(ws: ExcelJS.Worksheet, text: string, sub: string) {
  put(ws, 'A1', text);
  ws.getCell('A1').font = { bold: true, size: 14, color: { argb: NAVY } };
  put(ws, 'A2', sub);
  ws.getCell('A2').font = { italic: true, color: { argb: 'FF6B7280' } };
}

function section(ws: ExcelJS.Worksheet, row: number, text: string, width: number) {
  put(ws, `A${row}`, text);
  for (let c = 1; c <= width; c++) {
    const cell = ws.getCell(row, c);
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: SECTION_FILL } };
    cell.font = { bold: true, color: { argb: NAVY } };
  }
}

function totalRow(ws: ExcelJS.Worksheet, row: number, width: number) {
  for (let c = 1; c <= width; c++) {
    const cell = ws.getCell(row, c);
    cell.font = { ...(cell.font ?? {}), bold: true };
    cell.border = { top: { style: 'thin', color: { argb: 'FF9CA3AF' } } };
  }
}

export async function buildModel(): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Harbor Way Partners';
  wb.created = new Date('2026-11-10T09:00:00Z');

  // ---------------------------------------------------------------- Assumptions
  const a = wb.addWorksheet('Assumptions', { views: [{ state: 'frozen', ySplit: 2 }] });
  a.columns = [{ width: 34 }, { width: 16 }, { width: 30 }];
  title(a, '120 Harbor Way — Acquisition Model', 'Assumptions · USD · blue = input, black = formula');
  section(a, 4, 'Acquisition', 3);
  put(a, 'A5', 'Purchase price'); put(a, 'B5', 24500000, { fmt: USD, input: true });
  put(a, 'A6', 'Closing costs'); put(a, 'B6', 0.02, { fmt: PCT1, input: true }); put(a, 'C6', 'of purchase price');
  put(a, 'A7', 'Closing date'); put(a, 'B7', new Date(Date.UTC(2027, 0, 29)), { fmt: DATE, input: true });
  put(a, 'A8', 'Hold period (years)'); put(a, 'B8', 5, { fmt: '0', input: true });
  section(a, 10, 'Financing', 3);
  put(a, 'A11', 'Loan-to-value'); put(a, 'B11', 0.6, { fmt: PCT1, input: true });
  put(a, 'A12', 'Loan amount'); put(a, 'B12', '=B5*B11', { fmt: USD });
  put(a, 'A13', 'Interest rate'); put(a, 'B13', 0.065, { fmt: PCT2, input: true }); put(a, 'C13', 'fixed, monthly payments');
  put(a, 'A14', 'Amortization (years)'); put(a, 'B14', 30, { fmt: '0', input: true });
  put(a, 'A15', 'Annual debt service'); put(a, 'B15', '=-PMT(B13/12,B14*12,B12)*12', { fmt: USD });
  section(a, 17, 'Operations', 3);
  put(a, 'A18', 'Rent growth'); put(a, 'B18', 0.03, { fmt: PCT1, input: true }); put(a, 'C18', 'per year');
  put(a, 'A19', 'Vacancy & credit loss'); put(a, 'B19', 0.07, { fmt: PCT1, input: true }); put(a, 'C19', 'of gross potential rent');
  put(a, 'A20', 'Operating expenses ($/SF)'); put(a, 'B20', 11, { fmt: USD2, input: true }); put(a, 'C20', 'per rentable SF, year 1');
  put(a, 'A21', 'Expense growth'); put(a, 'B21', 0.025, { fmt: PCT1, input: true }); put(a, 'C21', 'per year');
  put(a, 'A22', 'Management fee'); put(a, 'B22', 0.03, { fmt: PCT1, input: true }); put(a, 'C22', 'of effective gross income');
  put(a, 'A23', 'Capital reserve ($/SF)'); put(a, 'B23', 0.35, { fmt: USD2, input: true }); put(a, 'C23', 'per rentable SF per year');
  section(a, 25, 'Exit', 3);
  put(a, 'A26', 'Exit cap rate'); put(a, 'B26', 0.0625, { fmt: PCT2, input: true });
  put(a, 'A27', 'Selling costs'); put(a, 'B27', 0.015, { fmt: PCT1, input: true }); put(a, 'C27', 'of gross sale price');
  put(a, 'A28', 'Discount rate'); put(a, 'B28', 0.09, { fmt: PCT1, input: true }); put(a, 'C28', 'for NPV');
  section(a, 30, 'Sources & Uses', 3);
  put(a, 'A31', 'Purchase price'); put(a, 'B31', '=B5', { fmt: USD });
  put(a, 'A32', 'Closing costs'); put(a, 'B32', '=B5*B6', { fmt: USD });
  put(a, 'A33', 'Total uses'); put(a, 'B33', '=B31+B32', { fmt: USD }); totalRow(a, 33, 2);
  put(a, 'A34', 'Senior loan'); put(a, 'B34', '=B12', { fmt: USD });
  put(a, 'A35', 'Sponsor equity'); put(a, 'B35', '=B33-B34', { fmt: USD });
  put(a, 'A36', 'Total sources'); put(a, 'B36', '=B34+B35', { fmt: USD }); totalRow(a, 36, 2);
  put(a, 'A37', 'Sources less uses (check)'); put(a, 'B37', '=B36-B33', { fmt: USD });
  a.getCell('A37').font = { italic: true, color: { argb: 'FF6B7280' } };

  // ---------------------------------------------------------------- Rent Roll
  const r = wb.addWorksheet('Rent Roll', { views: [{ state: 'frozen', ySplit: 3 }] });
  r.columns = [{ width: 28 }, { width: 8 }, { width: 12 }, { width: 14 }, { width: 14 }, { width: 14 }, { width: 15 }, { width: 11 }];
  title(r, 'Rent Roll — 120 Harbor Way', 'In-place leases as of the closing date');
  const hdr = ['Tenant', 'Suite', 'Leased SF', 'Lease start', 'Lease end', 'Rent ($/SF)', 'Annual rent', '% of rent'];
  hdr.forEach((h, i) => {
    const c = r.getCell(3, i + 1);
    c.value = h;
    c.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: NAVY } };
    c.alignment = { horizontal: i === 0 ? 'left' : 'right' };
  });
  const tenants: [string, string, number, Date, Date, number][] = [
    ['Harborview Pediatrics', '100', 9800, d(2021, 6, 1), d(2031, 5, 31), 48.0],
    ['Coastal Title Co.', '120', 4200, d(2022, 1, 1), d(2027, 12, 31), 44.5],
    ['Northwind Logistics', '200', 12500, d(2019, 9, 1), d(2028, 8, 31), 41.75],
    ['Meridian Wealth Partners', '300', 8600, d(2020, 4, 1), d(2027, 3, 31), 45.0],
    ['Bayside Physical Therapy', '310', 5400, d(2023, 2, 1), d(2030, 1, 31), 47.0],
    ['Pinecrest Software', '400', 11200, d(2022, 7, 1), d(2029, 6, 30), 43.25],
    ['Lumen Architecture', '420', 3900, d(2024, 5, 1), d(2029, 4, 30), 46.0],
  ];
  tenants.forEach((t, i) => {
    const row = 4 + i;
    put(r, `A${row}`, t[0], { input: true });
    put(r, `B${row}`, t[1], { input: true });
    put(r, `C${row}`, t[2], { fmt: SF, input: true });
    put(r, `D${row}`, t[3], { fmt: DATE, input: true });
    put(r, `E${row}`, t[4], { fmt: DATE, input: true });
    put(r, `F${row}`, t[5], { fmt: USD2, input: true });
    put(r, `G${row}`, `=C${row}*F${row}`, { fmt: USD });
    put(r, `H${row}`, `=G${row}/$G$11`, { fmt: PCT1 });
    r.getCell(`B${row}`).alignment = { horizontal: 'right' };
  });
  put(r, 'A11', 'Total / weighted average');
  put(r, 'C11', '=SUM(C4:C10)', { fmt: SF });
  put(r, 'F11', '=IFERROR(G11/C11,0)', { fmt: USD2 });
  put(r, 'G11', '=SUM(G4:G10)', { fmt: USD });
  put(r, 'H11', '=SUM(H4:H10)', { fmt: PCT1 });
  totalRow(r, 11, 8);
  put(r, 'A13', 'Rentable area (SF)'); put(r, 'C13', 62000, { fmt: SF, input: true });
  put(r, 'A14', 'Occupancy'); put(r, 'C14', '=C11/C13', { fmt: PCT1 });
  put(r, 'A15', 'Vacant SF'); put(r, 'C15', '=C13-C11', { fmt: SF });

  // ---------------------------------------------------------------- Cash Flow
  const cf = wb.addWorksheet('Cash Flow', { views: [{ state: 'frozen', xSplit: 1, ySplit: 4 }] });
  cf.columns = [{ width: 34 }, { width: 14 }, { width: 14 }, { width: 14 }, { width: 14 }, { width: 14 }];
  title(cf, 'Annual Cash Flow', 'Years from closing');
  const yc = ['B', 'C', 'D', 'E', 'F'];
  put(cf, 'A3', 'Year'); cf.getCell('A3').font = { bold: true };
  put(cf, 'A4', 'Year ending');
  yc.forEach((c, i) => {
    put(cf, `${c}3`, i + 1, { fmt: '"Year "0', bold: true });
    put(cf, `${c}4`, `=YEAR(Assumptions!$B$7)+${c}3`, { fmt: '0' });
    cf.getCell(`${c}3`).alignment = { horizontal: 'right' };
  });
  const cfRows: [number, string, (c: string) => string, string?][] = [
    [6, 'Gross potential rent', (c) => `='Rent Roll'!$G$11*(1+Assumptions!$B$18)^(${c}$3-1)`],
    [7, 'Vacancy & credit loss', (c) => `=-${c}6*Assumptions!$B$19`],
    [8, 'Effective gross income', (c) => `=${c}6+${c}7`, 'total'],
    [10, 'Operating expenses', (c) => `=-Assumptions!$B$20*'Rent Roll'!$C$13*(1+Assumptions!$B$21)^(${c}$3-1)`],
    [11, 'Management fee', (c) => `=-${c}8*Assumptions!$B$22`],
    [12, 'Total operating expenses', (c) => `=${c}10+${c}11`, 'total'],
    [14, 'Net operating income', (c) => `=${c}8+${c}12`, 'total'],
    [15, 'Capital reserves', (c) => `=-Assumptions!$B$23*'Rent Roll'!$C$13`],
    [16, 'Cash flow before debt service', (c) => `=${c}14+${c}15`, 'total'],
    [17, 'Debt service', () => `=-Assumptions!$B$15`],
    [18, 'Cash flow after debt service', (c) => `=${c}16+${c}17`, 'total'],
  ];
  for (const [row, label, f, kind] of cfRows) {
    put(cf, `A${row}`, label);
    for (const c of yc) put(cf, `${c}${row}`, f(c), { fmt: USD });
    if (kind === 'total') totalRow(cf, row, 6);
  }
  put(cf, 'A20', 'Debt service coverage');
  for (const c of yc) put(cf, `${c}20`, `=${c}14/-${c}17`, { fmt: MULT });
  // flag thin coverage the way an analyst would
  cf.addConditionalFormatting({
    ref: 'B20:F20',
    rules: [{ type: 'cellIs', operator: 'lessThan', priority: 1, formulae: ['1.25'], style: { font: { color: { argb: 'FF9C0006' }, bold: true }, fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFFC7CE' } } } }],
  });
  put(cf, 'A22', 'Chart: NOI and cash flow after debt service (below)');
  cf.getCell('A22').font = { italic: true, color: { argb: 'FF6B7280' } };

  // ---------------------------------------------------------------- Returns
  const rt = wb.addWorksheet('Returns');
  rt.columns = [{ width: 34 }, { width: 14 }, { width: 14 }, { width: 14 }, { width: 14 }, { width: 14 }, { width: 14 }];
  title(rt, 'Levered Returns', 'Equity cash flows, exit at end of hold');
  const rc = ['B', 'C', 'D', 'E', 'F', 'G'];
  put(rt, 'A3', 'Year'); rt.getCell('A3').font = { bold: true };
  rc.forEach((c, i) => { put(rt, `${c}3`, i, { fmt: '"Year "0', bold: true }); rt.getCell(`${c}3`).alignment = { horizontal: 'right' }; });
  put(rt, 'A4', 'Equity investment'); put(rt, 'B4', '=-Assumptions!B35', { fmt: USD });
  put(rt, 'A5', 'Cash flow after debt service');
  rc.slice(1).forEach((c, i) => put(rt, `${c}5`, `='Cash Flow'!${yc[i]}18`, { fmt: USD }));
  put(rt, 'A6', 'Gross sale price'); put(rt, 'G6', "='Cash Flow'!F14*(1+Assumptions!B18)/Assumptions!B26", { fmt: USD });
  put(rt, 'A7', 'Selling costs'); put(rt, 'G7', '=-G6*Assumptions!B27', { fmt: USD });
  put(rt, 'A8', 'Loan repayment'); put(rt, 'G8', '=FV(Assumptions!B13/12,Assumptions!B8*12,-Assumptions!B15/12,Assumptions!B12)', { fmt: USD });
  put(rt, 'A9', 'Levered cash flow');
  for (const c of rc) put(rt, `${c}9`, `=SUM(${c}4:${c}8)`, { fmt: USD });
  totalRow(rt, 9, 7);
  put(rt, 'A11', 'Levered IRR'); put(rt, 'B11', '=IRR(B9:G9)', { fmt: PCT1, bold: true });
  put(rt, 'A12', 'NPV at discount rate'); put(rt, 'B12', '=NPV(Assumptions!B28,C9:G9)+B9', { fmt: USD });
  put(rt, 'A13', 'Equity multiple'); put(rt, 'B13', '=SUM(C9:G9)/-B9', { fmt: MULT });
  put(rt, 'A14', 'Average cash-on-cash'); put(rt, 'B14', '=AVERAGE(C5:G5)/-B4', { fmt: PCT1 });

  const raw = Buffer.from((await wb.xlsx.writeBuffer()) as ArrayBuffer);
  const calculated = await recalcXlsx(raw);
  return addChartToXlsx(calculated, {
    sheet: 'Cash Flow', title: 'Net operating income and cash flow after debt service',
    categories: "'Cash Flow'!$B$4:$F$4",
    series: [{ name: 'Net operating income', values: "'Cash Flow'!$B$14:$F$14" }, { name: 'Cash flow after debt service', values: "'Cash Flow'!$B$18:$F$18" }],
    from: { col: 0, row: 22 }, to: { col: 6, row: 40 }, numFmt: '"$"#,##0',
  });
}

function d(y: number, m: number, day: number) {
  return new Date(Date.UTC(y, m - 1, day));
}

// ------------------------------------------------------------------ lease

const H = (text: string) => new Paragraph({ text, heading: HeadingLevel.HEADING_1, spacing: { before: 240, after: 120 } });
const P = (text: string) => new Paragraph({ children: [new TextRun(text)], spacing: { after: 160 }, alignment: AlignmentType.JUSTIFIED });

export const LEASE_PARAGRAPHS: Array<['title' | 'h' | 'p' | 'sub', string]> = [
  ['title', 'OFFICE LEASE'],
  ['sub', '120 Harbor Way, Suite 410'],
  ['p', 'This Office Lease (this “Lease”) is made as of November 20, 2026 (the “Effective Date”) between Harbor Way Owner LLC, a Delaware limited liability company (“Landlord”), and Brightline Dental Group, P.C., a California professional corporation (“Tenant”).'],
  ['h', '1. Premises'],
  ['p', 'Landlord leases to Tenant, and Tenant leases from Landlord, approximately 2,150 rentable square feet on the fourth floor of the building located at 120 Harbor Way (the “Building”), known as Suite 410 and shown on Exhibit A (the “Premises”).'],
  ['h', '2. Term'],
  ['p', 'The term of this Lease begins on January 1, 2027 (the “Commencement Date”) and ends on December 31, 2031, unless terminated earlier as provided in this Lease (the “Term”).'],
  ['p', 'Early access. Tenant may enter the Premises up to thirty (30) days before the Commencement Date to install furniture, equipment and cabling, provided that Tenant has delivered the insurance certificates required by Section 8.'],
  ['p', 'Renewal option. Tenant has one option to extend the Term for five (5) years at 95% of the then fair market rent, exercisable by written notice given at least nine (9) months before the end of the Term.'],
  ['h', '3. Base Rent'],
  ['p', 'Tenant shall pay annual base rent of $52.00 per rentable square foot, payable in equal monthly installments in advance on the first day of each month. Base rent increases by three percent (3%) on each anniversary of the Commencement Date.'],
  ['p', 'Base rent for the first two (2) months of the Term is abated, provided Tenant is not in default under Section 9.'],
  ['h', '4. Operating Expenses'],
  ['p', 'Tenant shall pay its proportionate share (3.47%) of operating expenses in excess of operating expenses for calendar year 2027 (the “Base Year”). Controllable operating expenses may not increase by more than five percent (5%) per year on a cumulative basis.'],
  ['h', '5. Use'],
  ['p', 'Tenant shall use the Premises only for a dental practice and related administrative offices, and for no other purpose without Landlord’s prior written consent.'],
  ['h', '6. Tenant Improvements'],
  ['p', 'Landlord shall provide a tenant improvement allowance of $55.00 per rentable square foot for the initial build-out of the Premises, to be disbursed against invoices and lien waivers. Any unused allowance remaining twelve (12) months after the Commencement Date is forfeited.'],
  ['h', '7. Assignment and Subletting'],
  ['p', 'Tenant shall not assign this Lease or sublet any part of the Premises without Landlord’s prior written consent, which Landlord shall not unreasonably withhold, condition or delay.'],
  ['h', '8. Insurance'],
  ['p', 'Tenant shall maintain commercial general liability insurance with limits of not less than $2,000,000 per occurrence, professional liability insurance customary for a dental practice, and property insurance covering Tenant’s equipment and improvements at full replacement cost.'],
  ['h', '9. Default'],
  ['p', 'Each of the following is an event of default: (a) Tenant fails to pay rent within five (5) days after written notice that it is due; or (b) Tenant fails to perform any other obligation within thirty (30) days after written notice, or such longer period as is reasonably necessary if the failure cannot be cured within thirty days and Tenant diligently pursues the cure.'],
  ['h', '10. Notices'],
  ['p', 'Notices must be in writing and delivered by hand, by nationally recognized overnight courier, or by email with a copy by courier, to Landlord at 500 Bay Street, Suite 1200, San Francisco, CA 94133, Attention: Asset Manager, and to Tenant at the Premises.'],
  ['h', '11. Miscellaneous'],
  ['p', 'This Lease is governed by the laws of the State of California. This Lease, including its exhibits, is the entire agreement of the parties and may be amended only in a writing signed by both parties.'],
];

export async function buildLease(): Promise<Buffer> {
  const children = LEASE_PARAGRAPHS.map(([kind, text]) => {
    if (kind === 'title') return new Paragraph({ text, heading: HeadingLevel.TITLE, alignment: AlignmentType.CENTER });
    if (kind === 'sub') return new Paragraph({ children: [new TextRun({ text, italics: true })], alignment: AlignmentType.CENTER, spacing: { after: 240 } });
    if (kind === 'h') return H(text);
    return P(text);
  });
  const doc = new Document({
    creator: 'Harbor Way Owner LLC',
    title: 'Office Lease — Suite 410',
    styles: { default: { document: { run: { font: 'Calibri', size: 22 } } } },
    sections: [{ children }],
  });
  return Buffer.from(await Packer.toBuffer(doc));
}
