/**
 * The lease: the redline and side-by-side views, the downloadable redline
 * with tracked changes, a clean three-way merge (#6) and one with conflicts
 * (#5) decided by typing the agreed wording.
 */
import JSZip from 'jszip';
import { parseDocx } from '../../../src/engine';
import { api, json, rawVersion, type ChangeRequestJson, type FileJson } from '../api';
import { assert, sleep } from '../harness';
import type { Ui } from '../ui';

const FINAL_TERM =
  'The term of this Lease begins on the later of January 1, 2027 and the date Landlord delivers the Premises with the Landlord Work substantially complete (the “Commencement Date”) and ends on December 31, 2036, unless terminated earlier as provided in this Lease (the “Term”).';
// lets the text area take focus before its contents are selected and replaced
const FOCUS_SETTLE_MS = 300;

const textOf = (blocks: Array<{ text: string }>): string =>
  blocks.map((block) => block.text).join('\n');

export async function documents(ui: Ui): Promise<void> {
  const { page } = ui;
  console.log('\nDocuments: redline, clean three-way merge (#6) and conflicts (#5)');
  await ui.switchUser('david');
  await ui.go('/cr/6/changes');
  await page.waitForSelector('[data-testid="doc-page"]');
  await ui.clickText('[data-testid="doc-change-item"]', 'Wording changed');
  await page.waitForSelector('[data-testid="doc-inspector"]');
  await ui.shot('19-document-redline');
  await ui.click('mode-sbs');
  await ui.shot('20-document-side-by-side');

  const redlineResponse = await api('/change-requests/6/redline', 'david');
  const redline = Buffer.from(await redlineResponse.arrayBuffer());
  const zip = await JSZip.loadAsync(redline);
  const documentXml = (await zip.file('word/document.xml')?.async('string')) ?? '';
  const tenantRedline = await json<ChangeRequestJson>('/change-requests/6');
  const head = await parseDocx(await rawVersion(tenantRedline.head.id));
  const acceptedAll = await parseDocx(redline);
  assert(
    /<w:ins w:id="\d+" w:author="Marcus Chen"/.test(documentXml) &&
      textOf(acceptedAll.blocks) === textOf(head.blocks),
    'the redline .docx carries real tracked changes by the author, and accepting them all gives the draft',
  );
  await ui.go('/cr/6');
  await ui.click('approve');
  await ui.click('submit-review');
  await ui.mergeEnabled();
  await ui.click('merge-button');
  await ui.waitText('Merged into Main as version');
  await page.waitForSelector('[data-testid="merge-verified"]');

  await ui.go('/cr/5');
  await ui.click('resolve-conflicts');
  await page.waitForSelector('[data-testid="conflict"]');
  const conflictCards = await page.$$('[data-testid="conflict"]');
  assert(
    conflictCards.length === 2,
    '2 document conflicts: Term paragraph edited on both sides, Early access deleted vs edited',
  );
  const termInput = await conflictCards[0].$('[data-testid="custom-input"]');
  if (!termInput) throw new Error('The Term conflict has no text area for a custom decision');
  // the box sits low in the first card, where the sticky merge footer can cover it while it counts
  // as in view: brought to the middle first, as a person would scroll to it, the click reaches it
  await termInput.evaluate((area) => area.scrollIntoView({ block: 'center' }));
  await termInput.click();
  await sleep(FOCUS_SETTLE_MS);
  await termInput.evaluate((area) => (area as HTMLTextAreaElement).select());
  await termInput.type(FINAL_TERM);
  await conflictCards[1].$eval('[data-testid="option-delete"]', (button) =>
    (button as HTMLElement).click(),
  );
  await ui.waitText('2 of 2 decided');
  await ui.shot('21-document-conflicts', true);
  await ui.press('complete-merge');
  await ui.waitText('Merged into Main as version');
  await page.waitForSelector('[data-testid="merge-verified"]');

  const lease = await json<FileJson>('/files/2');
  const merged = await parseDocx(await rawVersion(lease.main.id));
  const paragraphs = merged.blocks.map((block) => block.text);
  assert(paragraphs.includes(FINAL_TERM), 'merged lease contains the typed Term wording');
  assert(
    !paragraphs.some((text) => text.startsWith('Early access')),
    'Early access paragraph deleted as decided',
  );
  assert(
    paragraphs.some((text) => text.startsWith('Renewal option. Tenant has two options')),
    'non-conflicting renewal change merged automatically',
  );
  assert(
    paragraphs.some((text) => text.includes('successor dental practice')),
    'earlier tenant redline (#6) still present',
  );
  assert(
    merged.blocks.find((block) => block.text === '2. Term')?.level === 1,
    'heading styles preserved in the merged .docx',
  );
  await ui.shot('22-document-merged-and-verified', true);
}
