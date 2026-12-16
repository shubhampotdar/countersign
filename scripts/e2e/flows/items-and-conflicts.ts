/**
 * What is not a cell or a paragraph, on files the run builds itself (files.ts): a document that
 * arrives with tracked changes says so when it is added; a workbook's named range, note and
 * validation rule, and a document's header, each have a counted section in the changes; a formula
 * the app cannot recalculate is marked in the grid and listed; both sides changing one note, or
 * rewriting one clause, are decided on the merge page; the evidence keeps all of it, signed.
 */
import { json, post, type EvidenceJson } from '../api';
import { LEASE_DOC, RENT_BOOK, leaseDocument, rentWorkbook, type RentBook } from '../files';
import { assert, ok } from '../harness';
import type { Ui } from '../ui';
import {
  addFile,
  approve,
  asPerson,
  changeMain,
  editCell,
  openRequest,
  startDraft,
  upload,
} from '../workflow';

const HARBOR_WAY = 1;
/** the reason a stale cell gives on hover (cell-look.ts) */
const STALE_REASON = 'Not recalculated';
const TRACKED = 'Added by Lee';
const marcus = asPerson('marcus');
/** the draft's side of the rent workbook: every kind of item changed */
const DRAFT_BOOK: RentBook = {
  note: 'Monthly, in euros, before tax',
  rentRange: 'Rent!$B$1:$B$2',
  choices: 'Yes,No,Pending',
};
/** what the checks card and the merge box tell someone to do about a check that did not run */
const RECALCULATE_IN_EXCEL = 'Open the draft in Excel, save it, and upload it as a new version.';
const sarah = asPerson('sarah');

interface PreviewJson {
  conflicts: Array<{ id: string; kind: string; options: Array<{ key: string }> }>;
}

/** The section headings of the item changes on the page, as "Cell notes (1)". */
async function sectionHeadings(ui: Ui): Promise<string[]> {
  return ui.page.$$eval('[data-testid="item-sections"] h3', (headings) =>
    headings.map((heading) => (heading as HTMLElement).innerText.trim()),
  );
}

/** On the merge page: picks the draft's side of every conflict, then merges. */
/**
 * Checks are required in this workspace, so a value check that did not run (B2 was not
 * recalculated) blocks the merge and says what to do. A copy saved by Excel carries B2
 * recalculated (B1 1100, B2 2200): uploaded, nothing is stale, and the block goes. The rule is
 * left on.
 */
async function recalculatedInExcel(ui: Ui, crId: number, draftId: number): Promise<void> {
  await ui.go(`/cr/${crId}`);
  await ui.visible('not-recalculated-blocker');
  const blocked = await ui.textOf('[data-testid="merge-box"]');
  assert(
    blocked.includes('did not run') &&
      blocked.includes(RECALCULATE_IN_EXCEL) &&
      blocked.includes('B2'),
    'with checks required, a check not run on a value not recalculated blocks the merge, names the cell and says what to do',
  );
  await ui.shot('42b-merge-blocked-not-recalculated', true);
  await ui.switchUser('marcus');
  await ui.go(`/d/${draftId}`);
  await ui.upload(
    'upload-input',
    await rentWorkbook('Rent check - saved by Excel.xlsx', { ...DRAFT_BOOK, rent: 1100 }),
  );
  await ui.type('upload-message', 'Saved in Excel: formulas recalculated');
  await ui.click('upload-submit');
  await ui.waitText('Saved in Excel: formulas recalculated');
  await ui.go(`/cr/${crId}/changes`);
  await ui.visible('item-sections');
  assert(
    (await ui.page.$('[data-testid="not-recalculated"]')) === null,
    'a version saved by Excel has nothing left not recalculated',
  );
  await ui.go(`/cr/${crId}`);
  await ui.visible('merge-box');
  const freed = await ui.textOf('[data-testid="merge-box"]');
  assert(
    !freed.includes('did not run') && !freed.includes(RECALCULATE_IN_EXCEL),
    'and its checks run, so the merge is no longer blocked, with the rule still on',
  );
}

async function takeTheDraftsSide(ui: Ui, crId: number, expectRow: string): Promise<void> {
  await ui.go(`/cr/${crId}/merge`);
  await ui.visible(expectRow);
  await ui.page.$$eval('[data-testid="option-branch"]', (buttons) =>
    buttons.forEach((button) => (button as HTMLElement).click()),
  );
}

export async function itemsAndConflicts(ui: Ui): Promise<void> {
  const { page } = ui;
  console.log('\nItems, recalculation and notices, on a workbook and a document the run builds');
  // the person menu is in the app's top bar, so the flow starts in the app
  await ui.go('/');
  await ui.switchUser('marcus');

  // a document with tracked changes: the "File added" dialog says what that means
  const leasePath = await leaseDocument('Side letter.docx', { ...LEASE_DOC, tracked: TRACKED });
  await ui.go(`/w/${HARBOR_WAY}`);
  await ui.click('add-file');
  await ui.upload('add-file-input', leasePath);
  await page.waitForFunction(
    () =>
      !(document.querySelector('[data-testid="add-file-submit"]') as HTMLButtonElement | null)
        ?.disabled,
  );
  await ui.click('add-file-submit');
  const added = await ui.visible('notices');
  const said = await added.evaluate((element) => (element as HTMLElement).innerText);
  assert(
    said.includes('tracked changes (1 insertion, by Lee)'),
    'a document added with tracked changes keeps a dialog open that says so, until it is read',
  );
  await ui.shot('41-file-added-with-tracked-changes');
  await ui.clickText('a', 'Open the file');
  await page.waitForFunction(() => location.pathname.startsWith('/f/'));
  const leaseId = ui.idInUrl('/f/');

  // the workbook: Main changes the note one way while a draft changes it, and more, another
  const book = await addFile(marcus, HARBOR_WAY, await rentWorkbook('Rent check.xlsx', RENT_BOOK));
  const draftId = await startDraft(marcus, book.id, 'Rent terms');
  await upload(marcus, draftId, await rentWorkbook('Rent check - draft.xlsx', DRAFT_BOOK));
  // typed in the app: the INDIRECT formula it feeds cannot be recalculated here
  await editCell(marcus, draftId, 'Rent', 'B1', '1100');
  await changeMain(
    marcus,
    sarah,
    book.id,
    await rentWorkbook('Rent check - main.xlsx', {
      ...RENT_BOOK,
      note: 'Monthly, in euros, after tax',
    }),
    'Rent note after tax',
  );
  const bookCr = await openRequest(marcus, draftId, 'Rent terms: range, note and choices', []);

  await ui.go(`/cr/${bookCr}/changes`);
  await ui.visible('item-sections');
  const bookSections = await sectionHeadings(ui);
  assert(
    ['Defined names (1)', 'Cell notes (1)', 'Data validation rules (1)'].every((heading) =>
      bookSections.includes(heading),
    ),
    `workbook changes: a counted section for each kind of item (${bookSections.join(', ')})`,
  );
  const noteRow = await ui.textOf('[data-testid="item-sections"] [data-testid="item-change"]');
  assert(noteRow.includes('Changed'), 'each item says whether it was added, removed or changed');
  await ui.visible('not-recalculated');
  await ui.clickText('[data-testid="not-recalculated"] button', 'B2');
  const stale = await page.waitForSelector('table.sheet td.stale', { visible: true });
  const staleTitle = (await stale?.evaluate((cell) => cell.getAttribute('title') ?? '')) ?? '';
  assert(
    staleTitle.startsWith(STALE_REASON),
    'a formula the app could not recalculate is listed, and marked in the grid with the reason',
  );
  await ui.shot('42-workbook-items-and-not-recalculated', true);
  await recalculatedInExcel(ui, bookCr, draftId);

  await approve(sarah, bookCr);
  await takeTheDraftsSide(ui, bookCr, 'item-conflict');
  // every conflict decided: the footer says what merging will do beside the button
  await ui.measure('every conflict decided');
  // the notices sit at the top of the page; beside the button a line counts them and links there
  const notices = await ui.textOf('#merge-notices');
  assert(
    notices.includes('may be out of date') && notices.includes('Rent!B2'),
    'before anyone merges, the page says what the merge cannot recalculate',
  );
  const pointer = await page.$eval('[data-testid="footer-notices"] a', (link) =>
    link.getAttribute('href'),
  );
  assert(
    pointer === '#merge-notices',
    'beside the merge button: a line that links to those notices',
  );
  await ui.shot('43-item-conflict-decided');
  await ui.press('complete-merge');
  await ui.waitText('Merged into Main as version');
  ok('both sides changed one cell note: decided on the merge page as an item, and merged');

  await ui.go(`/cr/${bookCr}/evidence`);
  await ui.visible('evidence-items');
  const signature = await ui.textOf('[data-testid="evidence-signature"]');
  assert(
    signature.includes('Signed by this installation'),
    'the evidence lists the item changes, signed by this installation',
  );
  const bookEvidence = await json<EvidenceJson>(`/change-requests/${bookCr}/evidence`);
  assert(
    bookEvidence.conflicts.some((conflict) => conflict.kind === 'item'),
    'and the item conflict, by its kind, with the decision taken',
  );
  await ui.waitText('Both sides changed this differently');
  await ui.shot('44-evidence-items-and-signature', true);

  // the document: Main rewrites clause 2 one way, the draft another, and changes the header
  const docDraft = await startDraft(marcus, leaseId, 'Consideration clause');
  await upload(
    marcus,
    docDraft,
    await leaseDocument('Side letter - draft.docx', {
      header: 'Final',
      clause: '2. Consideration: a yearly sum of 15,000 payable quarterly in advance.',
      tracked: TRACKED,
    }),
  );
  await changeMain(
    marcus,
    sarah,
    leaseId,
    await leaseDocument('Side letter - main.docx', {
      ...LEASE_DOC,
      clause: '2. Payment: monthly instalments of EUR 1,100 are due on the first business day.',
      tracked: TRACKED,
    }),
    'Payment clause',
  );
  const docCr = await openRequest(marcus, docDraft, 'Consideration instead of rent', []);
  await ui.go(`/cr/${docCr}/changes`);
  await ui.visible('item-sections');
  assert(
    (await sectionHeadings(ui)).includes('Headers (1)'),
    'document changes: the header has its own counted section',
  );
  assert(
    (await ui.textOf('[data-testid="notices"]')).includes('tracked changes'),
    'the tracked changes the document carries are said on its changes, not hidden',
  );
  await ui.shot('45-document-header-change');

  await approve(sarah, docCr);
  const preview = await post<PreviewJson>(`/change-requests/${docCr}/merge-preview`, {}, 'marcus');
  assert(
    preview.conflicts.map((conflict) => conflict.kind).join() === 'paragraph-replace',
    'both sides rewrote clause 2: one conflict, “both sides replaced these paragraphs”',
  );
  await takeTheDraftsSide(ui, docCr, 'conflict');
  const typed = await page.$$('[data-testid="conflict"] [data-testid="custom-input"]');
  assert(typed.length === 0, 'a rewritten clause is taken from one side or the other, never typed');
  await ui.shot('46-paragraph-replace-decided');
  await ui.press('complete-merge');
  await ui.waitText('Merged into Main as version');
  ok('the draft’s clause and header are merged into Main');
}
