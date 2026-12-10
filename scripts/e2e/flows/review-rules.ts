/**
 * Who an approval counts for, and how fast people may comment, on the demo:
 * - an approval by someone who added a version does not count, and the page says so and why,
 *   until someone who wrote none of it approves;
 * - a version added while the change request was closed is on its timeline as such, and the
 *   approval given before does not come back when it is reopened;
 * - the comment after the limit (60 in ten minutes) is refused: what was typed stays, and the box
 *   says when the person can comment again.
 * Each uses a small workbook of its own whose versions change only the note on B1, so its checks
 * pass where the workspace requires them.
 */
import { attempt } from '../api';
import { RENT_BOOK, rentWorkbook } from '../files';
import { assert, ok } from '../harness';
import type { Ui } from '../ui';
import { addFile, approve, asPerson, openRequest, startDraft, upload } from '../workflow';

const HARBOR_WAY = 1;
const marcus = asPerson('marcus');
const elena = asPerson('elena');
const MISSING_ONE = 'Needs 1 more approval from someone who did not write this change.';
/** the server's comment limit: `COMMENTS_PER_PERSON` */
const COMMENT_LIMIT = 60;

/** Marcus's change request on a workbook of its own, its draft's first version a new note. */
async function noteChange(
  name: string,
  reviewers: string[],
): Promise<{ crId: number; draftId: number }> {
  const file = await addFile(marcus, HARBOR_WAY, await rentWorkbook(`${name}.xlsx`, RENT_BOOK));
  const draftId = await startDraft(marcus, file.id, name);
  await upload(
    marcus,
    draftId,
    await rentWorkbook(`${name} - v1.xlsx`, { ...RENT_BOOK, note: 'Monthly, net of VAT' }),
  );
  return { crId: await openRequest(marcus, draftId, name, reviewers), draftId };
}

/** The merge box's words, once they hold `words`. */
async function mergeBoxSays(ui: Ui, words: string): Promise<void> {
  await ui.page.waitForFunction(
    (wanted) => document.querySelector('[data-testid="merge-box"]')?.textContent?.includes(wanted),
    {},
    words,
  );
}

async function approvalByAWriter(ui: Ui): Promise<void> {
  const name = 'Service charge note';
  const { crId, draftId } = await noteChange(name, ['elena', 'sarah']);
  // Elena adds a version of her own, so she wrote part of the change
  await upload(
    elena,
    draftId,
    await rentWorkbook(`${name} - v2.xlsx`, {
      ...RENT_BOOK,
      note: 'Monthly, net of VAT, in euros',
    }),
  );
  await ui.switchUser('elena');
  await ui.go(`/cr/${crId}`);
  await ui.click('approve');
  await ui.click('submit-review');
  await ui.page.waitForFunction(() =>
    document
      .querySelector('[data-testid="reviewer-state-elena"]')
      ?.textContent?.includes('Approval does not count'),
  );
  const row = await ui.textOf('[data-testid="reviewer-state-elena"]');
  const tally = await ui.textOf('[data-testid="approval-count"]');
  assert(
    row.includes('added a version to this draft, so their approval does not count') &&
      tally.startsWith('0 approvals'),
    'an approval by someone who added a version is shown as not counting, with why, and is not counted',
  );
  await mergeBoxSays(ui, MISSING_ONE);
  ok('the merge box says one more approval is needed from someone who did not write the change');
  await ui.shot('53-approval-does-not-count', true);

  await ui.switchUser('sarah');
  await ui.go(`/cr/${crId}`);
  await ui.click('approve');
  await ui.click('submit-review');
  await ui.switchUser('marcus');
  await ui.go(`/cr/${crId}`);
  await ui.mergeEnabled();
  await ui.click('merge-button');
  await ui.waitText('Merged into Main as version');
  ok('an approval by someone who wrote none of it lets the change request merge');
}

async function versionWhileClosed(ui: Ui): Promise<void> {
  const name = 'Late fee note';
  const { crId, draftId } = await noteChange(name, ['elena']);
  await approve(elena, crId);
  await marcus(`/change-requests/${crId}/close`, { method: 'POST' });
  await upload(
    marcus,
    draftId,
    await rentWorkbook(`${name} - while closed.xlsx`, {
      ...RENT_BOOK,
      note: 'Monthly, late fee 2%',
    }),
  );
  await marcus(`/change-requests/${crId}/reopen`, { method: 'POST' });
  await ui.switchUser('marcus');
  await ui.go(`/cr/${crId}`);
  await ui.page.waitForFunction(() =>
    [...document.querySelectorAll('.tl-item')].some((item) =>
      (item as HTMLElement).innerText.includes('while this was closed'),
    ),
  );
  ok('a version added while the change request was closed is on its timeline as such');
  await mergeBoxSays(ui, MISSING_ONE);
  const row = await ui.textOf('[data-testid="reviewer-state-elena"]');
  assert(
    !(await ui.textOf('[data-testid="approval-count"]')).startsWith('1') &&
      !/^\s*Approved\s*$/m.test(row),
    'reopened, the approval given before the version does not count again',
  );
  await ui.shot('54-version-while-closed', true);
}

async function commentLimit(ui: Ui): Promise<void> {
  const { crId } = await noteChange('Comment limit', []);
  // up to the limit through the API (earlier flows' comments count too), the last on the page
  for (let sent = 0; sent < COMMENT_LIMIT; sent++) {
    const response = await attempt(`/change-requests/${crId}/comments`, 'elena', {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ body: `Note ${sent + 1}`, anchor: null }),
    });
    if (response.status === 429) break;
    if (!response.ok) throw new Error(`comment: ${response.status} ${await response.text()}`);
  }
  await ui.switchUser('elena');
  await ui.go(`/cr/${crId}`);
  const words = 'One more thought on the note';
  await ui.type('new-comment', words);
  await ui.click('post-comment');
  await ui.waitText('You can comment again at');
  const kept = await ui.page.$eval(
    '[data-testid="new-comment"]',
    (box) => (box as HTMLTextAreaElement).value,
  );
  const held = await ui.page.$eval(
    '[data-testid="post-comment"]',
    (button) => (button as HTMLButtonElement).disabled,
  );
  assert(
    kept === words && held,
    'the comment after the limit is refused: the text stays, and the box says when to try again',
  );
  await ui.shot('55-comment-limit');
}

export async function reviewRules(ui: Ui): Promise<void> {
  console.log('\nWho an approval counts for, and how fast people may comment');
  // the person menu is in the app's top bar, so the flow starts in the app
  await ui.go('/');
  await approvalByAWriter(ui);
  await versionWhileClosed(ui);
  await commentLimit(ui);
}
