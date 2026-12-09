/**
 * Demo helper: produce an "edited in Excel/Word" copy of a draft's latest
 * version, so the download -> edit -> upload story can be shown without
 * Office installed. The same recipe is used by the seed script to write the
 * files in examples/.
 */
import {
  applyEdits,
  applyParagraphEdits,
  type CellEdit,
  cellKey,
  parseDocx,
  parseXlsx,
  type SheetModel,
  type WorkbookModel,
} from '../../engine';

const rowOf = (sheet: SheetModel, label: string) =>
  Object.values(sheet.cells).find((c) => c.c === 1 && c.value === label)?.r;

export async function sampleEditXlsx(
  buf: Buffer,
  opts: { mistake?: boolean } = {},
): Promise<Buffer> {
  const m: WorkbookModel = await parseXlsx(buf);
  const a = m.sheets.find((s) => s.name === 'Assumptions');
  const cf = m.sheets.find((s) => s.name === 'Cash Flow');
  const rr = m.sheets.find((s) => s.name === 'Rent Roll');
  if (!a || !cf || !rr) throw new Error('The sample edit only knows the Harbor Way model layout.');
  const opexRow = rowOf(a, 'Operating expenses ($/SF)');
  const growthRow = rowOf(a, 'Expense growth');
  const reserveRow = rowOf(a, 'Capital reserve ($/SF)');
  const resRow = rowOf(cf, 'Capital reserves');
  const noiRow = rowOf(cf, 'Net operating income');
  const areaRow = rowOf(rr, 'Rentable area (SF)');
  if (!opexRow || !growthRow || !reserveRow || !resRow || !noiRow || !areaRow)
    throw new Error('Model layout not recognised.');
  const opex = a.cells[cellKey(opexRow, 2)].value as number;
  const edits: CellEdit[] = [
    {
      kind: 'set',
      sheet: 'Assumptions',
      addr: `B${opexRow}`,
      input: String(Math.round((opex + 0.4) * 100) / 100),
    },
  ];
  // capital reserves now grow with expense inflation (a formula change across five years)
  for (const col of ['B', 'C', 'D', 'E', 'F']) {
    edits.push({
      kind: 'set',
      sheet: 'Cash Flow',
      addr: `${col}${resRow}`,
      input: `=-Assumptions!$B$${reserveRow}*'Rent Roll'!$C$${areaRow}*(1+Assumptions!$B$${growthRow})^(${col}$3-1)`,
    });
  }
  if (opts.mistake) {
    // a classic: someone types over a formula with a number
    const v = cf.cells[cellKey(noiRow, 4)].value as number;
    edits.push({
      kind: 'set',
      sheet: 'Cash Flow',
      addr: `D${noiRow}`,
      input: String(Math.round(v / 1000) * 1000 + 25000),
    });
  }
  return applyEdits(buf, edits);
}

export async function sampleEditDocx(buf: Buffer): Promise<Buffer> {
  const m = await parseDocx(buf);
  const idx = (prefix: string) => m.blocks.findIndex((b) => b.text.startsWith(prefix));
  const notices = idx('Notices must be in writing');
  const insurance = idx('Tenant shall maintain commercial general liability');
  if (notices < 0 || insurance < 0)
    throw new Error('The sample edit only knows the Suite 410 lease layout.');
  return applyParagraphEdits(buf, [
    {
      index: notices,
      text: m.blocks[notices].text.replace(
        '500 Bay Street, Suite 1200, San Francisco, CA 94133',
        'One Market Plaza, Spear Tower, Suite 3600, San Francisco, CA 94105',
      ),
    },
    {
      index: insurance,
      text: m.blocks[insurance].text.replace(
        '$2,000,000 per occurrence',
        '$3,000,000 per occurrence and $5,000,000 in the aggregate',
      ),
    },
  ]);
}
