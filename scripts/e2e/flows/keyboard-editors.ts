/**
 * Both editors from the keyboard alone: Tab reaches the place to edit, Enter opens it, the change
 * is typed, Tab reaches the note and Save, Enter saves. No pointer event is sent; what is saved is
 * checked through the API.
 */
import type { Page } from 'puppeteer-core';
import { json, type DraftJson, type WorkspaceJson } from '../api';
import { assert, ok } from '../harness';
import type { Ui } from '../ui';
import { asPerson, startDraft } from '../workflow';

const priya = asPerson('priya');
/** enough presses to pass the header and toolbar of either editor */
const MOST_TABS = 80;

/** Presses Tab (Shift+Tab with `back`) until `selector` holds the focus; fails if it never does. */
async function tabTo(page: Page, selector: string, what: string, back = false): Promise<void> {
  for (let n = 0; n < MOST_TABS; n++) {
    if (await page.evaluate((sel) => document.activeElement?.matches(sel) ?? false, selector))
      return;
    if (back) await page.keyboard.down('Shift');
    await page.keyboard.press('Tab');
    if (back) await page.keyboard.up('Shift');
  }
  throw new Error(`Tab never reached ${what}`);
}

async function versionCount(draftId: number): Promise<number> {
  return (await json<DraftJson>(`/drafts/${draftId}`, 'priya')).versions.length;
}

/** The note is above what was edited: reached back with Shift+Tab, then Tab on to Save. */
async function savedByKeyboard(ui: Ui, draftId: number, saveId: string): Promise<void> {
  const { page } = ui;
  await tabTo(page, 'input[aria-label="Describe your change"]', 'the note', true);
  await page.keyboard.type('Changed from the keyboard');
  await tabTo(page, `[data-testid="${saveId}"]`, 'Save');
  await page.keyboard.press('Enter');
  await page.waitForFunction(() => /^\/d\/\d+$/.test(location.pathname), { timeout: 30000 });
  assert((await versionCount(draftId)) === 1, 'saved from the keyboard: one new version');
}

export async function keyboardEditors(ui: Ui): Promise<void> {
  console.log('\nBoth editors from the keyboard alone');
  const { page } = ui;
  await ui.go('/');
  await ui.switchUser('priya');

  const sheetDraft = await startDraft(priya, 1, 'Keyboard: workbook');
  await ui.go(`/d/${sheetDraft}/edit`);
  await ui.visible('editor-grid');
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  await tabTo(page, '[role="grid"] [tabindex="0"]', 'the grid');
  await page.keyboard.press('ArrowDown');
  await page.keyboard.press('ArrowRight');
  await page.keyboard.press('Enter');
  assert(
    await page.evaluate(
      () => document.activeElement?.getAttribute('data-testid') === 'formula-input',
    ),
    'Enter on a cell takes the focus to the formula bar',
  );
  await page.keyboard.type('4242');
  await page.keyboard.press('Enter');
  await savedByKeyboard(ui, sheetDraft, 'save-edits');
  ok('the workbook editor: a cell changed and saved without the pointer');

  const workspaces = await json<{ workspaces: Array<{ id: number }> }>('/bootstrap', 'priya');
  let docFile: number | null = null;
  for (const { id } of workspaces.workspaces) {
    const found = (await json<WorkspaceJson>(`/workspaces/${id}`, 'priya')).files.find(
      (f) => f.kind === 'docx',
    );
    if (found) {
      docFile = found.id;
      break;
    }
  }
  assert(docFile !== null, 'a document to edit');
  const docDraft = await startDraft(priya, docFile, 'Keyboard: document');
  await ui.go(`/d/${docDraft}/edit`);
  await ui.page.waitForSelector('.blk[role="button"]', { visible: true });
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  await tabTo(page, '.blk[role="button"]', 'a paragraph');
  await page.keyboard.press('Enter');
  assert(
    await page.evaluate(
      () => document.activeElement?.getAttribute('data-testid') === 'para-editor',
    ),
    'Enter on a paragraph takes the focus to its wording',
  );
  await page.keyboard.press('End');
  await page.keyboard.type(' Changed from the keyboard.');
  await savedByKeyboard(ui, docDraft, 'save-doc-edits');
  ok('the document editor: a paragraph changed and saved without the pointer');
}
