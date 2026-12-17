/**
 * The lease: the redline and side-by-side views, the downloadable redline
 * with tracked changes, a clean three-way merge (#6) and one with conflicts
 * (#5) decided by typing the agreed wording.
 */
import JSZip from 'jszip';
import { parseDocx } from '../../../src/engine';
import { api, json, rawVersion, type ChangeRequestJson, type FileJson } from '../api';
import { assert, sleep } from '../harness';
import type { ElementHandle } from 'puppeteer-core';
import type { Ui } from '../ui';

const FINAL_TERM =
  'The term of this Lease begins on the later of January 1, 2027 and the date Landlord delivers the Premises with the Landlord Work substantially complete (the “Commencement Date”) and ends on December 31, 2036, unless terminated earlier as provided in this Lease (the “Term”).';
// both sides changed the one sentence of the renewal option (two options; full market rent), so
// it is a conflict, decided by typing wording that keeps both
const FINAL_RENEWAL =
  'Renewal option. Tenant has two options to extend the Term, each for five (5) years, at 100% of the then fair market rent, exercisable by written notice given at least nine (9) months before the end of the Term.';
// lets the text area take focus before its contents are selected and replaced
const FOCUS_SETTLE_MS = 300;

const textOf = (blocks: Array<{ text: string }>): string =>
  blocks.map((block) => block.text).join('\n');

/** Types `words` as the decision of a conflict card, over what its text area held. */
async function typeDecision(card: ElementHandle, words: string): Promise<void> {
  const input = await card.$('[data-testid="custom-input"]');
  if (!input) throw new Error('A conflict has no text area for a custom decision');
  // the box may sit low in its card, where the sticky merge footer can cover it while it counts
  // as in view: brought to the middle first, as a person would scroll to it, the click reaches it
  await input.evaluate((area) => area.scrollIntoView({ block: 'center' }));
  await input.click();
  await sleep(FOCUS_SETTLE_MS);
  await input.evaluate((area) => (area as HTMLTextAreaElement).select());
  await input.type(words);
}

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
  const base = await parseDocx(await rawVersion(tenantRedline.base.id));
  const before = await parseDocx(await rawVersion(tenantRedline.main.id));
  await ui.go('/cr/6');
  await ui.click('approve');
  await ui.click('submit-review');
  // Main moved under this draft: paragraphs both sides edited may be combined, so the request page
  // sends the merge to the merge page, to be looked at before it is made
  await ui.click('review-merge');
  await page.waitForFunction(() => location.pathname === '/cr/6/merge');
  const combined = await page.$$eval('[data-testid="combined-paragraphs"] li .grow', (items) =>
    items.map((item) => item.textContent ?? ''),
  );
  await ui.press('complete-merge');
  await ui.waitText('Merged into Main as version');
  await page.waitForSelector('[data-testid="merge-verified"]');
  const afterClean = await parseDocx(await rawVersion((await json<FileJson>('/files/2')).main.id));
  const heldNow = afterClean.blocks.map((block) => block.text);
  // each side's edits (its paragraphs the base did not have) are in Main as that side wrote them,
  // unless the merge combined one with the other side's edit, and then the page listed it
  const started = new Set(base.blocks.map((block) => block.text));
  const edits = [...before.blocks, ...head.blocks]
    .map((block) => block.text)
    .filter((text) => !started.has(text));
  const missing = edits.filter((text) => !heldNow.includes(text));
  assert(
    combined.every((text) => heldNow.some((held) => held.startsWith(text.replace(/…$/, '')))) &&
      (combined.length > 0 || missing.length === 0),
    `the clean merge (#6), made from the merge page, gives Main both sides' edits${combined.length ? `, with the ${combined.length} combined paragraph(s) listed before merging` : ''}`,
  );

  await ui.go('/cr/5');
  await ui.click('resolve-conflicts');
  await page.waitForSelector('[data-testid="conflict"]');
  const conflictCards = await page.$$('[data-testid="conflict"]');
  const cardText = await Promise.all(
    conflictCards.map((card) => card.evaluate((element) => element.textContent ?? '')),
  );
  const cardWith = (words: string): ElementHandle => {
    const at = cardText.findIndex((text) => text.includes(words));
    if (at < 0) throw new Error(`No conflict card holds “${words}”`);
    return conflictCards[at];
  };
  assert(
    conflictCards.length === 3,
    '3 document conflicts: the Term edited on both sides, Early access deleted vs edited, and the renewal option’s one sentence edited on both sides',
  );
  await typeDecision(cardWith('The term of this Lease'), FINAL_TERM);
  await cardWith('Early access').$eval('[data-testid="option-delete"]', (button) =>
    (button as HTMLElement).click(),
  );
  await typeDecision(cardWith('Renewal option'), FINAL_RENEWAL);
  await ui.waitText('3 of 3 decided');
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
    paragraphs.includes(FINAL_RENEWAL),
    'merged lease contains the typed renewal wording, with both sides’ edits',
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
