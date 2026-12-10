/**
 * A three-way merge with an inserted row (#3, Brightline Dental) while Main
 * deleted another: the impact rule's named approver, the lossless writer that
 * patches Main's package, and the self-check of the written file.
 */
import JSZip from 'jszip';
import { parseXlsx } from '../../../src/engine';
import { attempt, hasChart, json, rawVersion, type ChangeRequestJson, type FileJson } from '../api';
import { assert } from '../harness';
import { cellAt, findCell, sheetNamed } from '../models';
import type { Ui } from '../ui';

/** Rows 4 to 10 of the rent roll hold the tenants, column A their names. */
const TENANT_ROWS = { first: 4, last: 10 };
const NAME_COL = 1;
/** Column G, the annual rent the total row sums. */
const RENT_COL = 7;

export async function structuralMerge(ui: Ui): Promise<void> {
  const { page } = ui;
  console.log(
    '\nThree-way merge with an inserted row (#3 Brightline Dental): impact rule, lossless writer, self-check',
  );
  await ui.switchUser('elena');
  await ui.go('/cr/3');
  await ui.waitText('No conflicts with Main');
  await page.waitForSelector('[data-testid="rule-row"]');
  await ui.shot('14-impact-rule-needs-partner', true);
  const brightline = await json<ChangeRequestJson>('/change-requests/3');
  const sharedOutputs = brightline.interactions?.sharedOutputs;
  assert(
    sharedOutputs?.includes('Levered IRR'),
    `interaction warning (non-blocking): both sides’ changes feed ${sharedOutputs?.join(', ')}`,
  );
  await page.waitForSelector('[data-testid="interactions"]');
  const rule = brightline.rule;
  const triggered = rule?.triggered ?? [];
  const movedOutputs = triggered.map((output) => `${output.label} ${output.deltaText}`).join(', ');
  assert(
    triggered.some((output) => output.label === 'Levered IRR'),
    `rule triggered: ${movedOutputs} > ${rule?.bps} bps needs ${rule?.approverName}`,
  );
  await ui.click('approve');
  await ui.click('submit-review');
  await ui.waitText('Approved');
  const refused = await attempt('/change-requests/3/merge', 'elena', {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    // the versions the page showed: the rule is what refuses, not a moved Main
    body: JSON.stringify({
      resolutions: {},
      mainVersionId: brightline.main.id,
      draftVersionId: brightline.head.id,
    }),
  });
  assert(
    refused.status === 409 && /Sarah Whitfield/.test(await refused.text()),
    'the server refuses the merge until the named approver signs off',
  );
  await ui.approveAs('sarah', 3);
  await ui.mergeEnabled();
  await ui.click('merge-button');
  await ui.waitText('Merged into Main as version');
  await page.waitForSelector('[data-testid="merge-verified"]');

  const file = await json<FileJson>('/files/1');
  const merged = await rawVersion(file.main.id);
  const rentRoll = sheetNamed(await parseXlsx(merged), 'Rent Roll');
  const tenantCells = Object.values(rentRoll.cells).filter(
    (cell) => cell.c === NAME_COL && cell.r >= TENANT_ROWS.first && cell.r <= TENANT_ROWS.last,
  );
  tenantCells.sort((a, b) => a.r - b.r);
  const names = tenantCells.map((cell) => cell.value);
  assert(
    names.includes('Brightline Dental Group') && !names.includes('Coastal Title Co.'),
    `merged rent roll keeps Main’s deletion and the draft’s insertion: ${names.join(', ')}`,
  );
  const totalLabel = findCell(
    rentRoll,
    (cell) => cell.value === 'Total / weighted average',
    'total row',
  );
  const totalFormula = cellAt(rentRoll, totalLabel.r, RENT_COL).formula;
  assert(
    totalFormula === `SUM(G4:G${totalLabel.r - 1})`,
    `total formula covers every tenant: =${totalFormula}`,
  );
  assert(
    file.versions[0].writeMode === 'patch',
    'written by patching Main’s package (rows shifted in place), not rebuilt',
  );
  assert(await hasChart(merged), 'the chart in the model survived the structural merge');
  const zip = await JSZip.loadAsync(merged);
  // the Cash Flow sheet, the third in the package, flags coverage below 1.25x in red
  const cashFlowSheet = await zip.file('xl/worksheets/sheet3.xml')?.async('string');
  assert(
    /conditionalFormatting sqref="B20:F20"/.test(cashFlowSheet ?? ''),
    'the conditional format on debt service coverage survived',
  );
  const { selfCheck } = (await json<ChangeRequestJson>('/change-requests/3')).mergeRecord;
  assert(
    selfCheck.ok && selfCheck.confirmed.fromDraft > 0 && selfCheck.confirmed.fromMain > 0,
    `merge verified: ${selfCheck.confirmed.fromDraft} draft changes and ${selfCheck.confirmed.fromMain} Main changes confirmed in the written file`,
  );
}
