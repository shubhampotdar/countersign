/**
 * The clean path on the Harbor Way model: a draft, an upload of a stamped copy,
 * a change request with its key outputs and checks, the diff and a comment,
 * approval under the impact sign-off rule, and a verified merge.
 */
import { writeFileSync } from 'node:fs';
import path from 'node:path';
import { readStamp } from '../../../src/engine';
import { api, attempt, json, type ChangeRequestJson, type FileJson } from '../api';
import { DATA, assert, ok, stampKey } from '../harness';
import type { Ui } from '../ui';

/** The narrowest screen measured: a phone. */
const PHONE_PX = 375;
/** A box narrower than this cannot show what is typed in it. */
const FIND_BOX_LEAST_PX = 120;

/**
 * Find in this sheet at a phone's width (sixteenth web look, should 4): the box keeps a usable
 * width and every button stays inside the bar, which wraps rather than cutting Close off.
 * Seventeenth look: at a phone's width it all fits on one line, Close included.
 */
async function findBarOnAPhone(ui: Ui): Promise<void> {
  const { page } = ui;
  const viewport = page.viewport();
  if (!viewport) throw new Error('The page has no viewport to narrow');
  await page.setViewport({ ...viewport, width: PHONE_PX });
  try {
    await page.click('button[aria-label="Find in this sheet"]');
    await page.waitForSelector('[data-testid="find-bar"] input');
    const measured = await page.$eval('[data-testid="find-bar"]', (bar) => {
      const edge = bar.getBoundingClientRect();
      const box = (bar.querySelector('input') as HTMLElement).getBoundingClientRect();
      const cut = [...bar.querySelectorAll('button')]
        .filter((button) => {
          const at = button.getBoundingClientRect();
          return at.left < edge.left - 1 || at.right > Math.min(edge.right, innerWidth) + 1;
        })
        .map((button) => button.getAttribute('aria-label') ?? button.textContent ?? '');
      // on one line: every button's middle level with the box's
      const boxMiddle = box.top + box.height / 2;
      const apart = [...bar.querySelectorAll('button')].filter((button) => {
        const at = button.getBoundingClientRect();
        return Math.abs(at.top + at.height / 2 - boxMiddle) > 4;
      }).length;
      return { box: box.width, cut, apart };
    });
    assert(
      measured.box >= FIND_BOX_LEAST_PX && measured.cut.length === 0 && measured.apart === 0,
      `Find in this sheet at ${PHONE_PX} px: a box ${Math.round(measured.box)} px wide, every button inside the bar and on its line${measured.apart ? ` (${measured.apart} on another line)` : ''}${measured.cut.length ? ` (cut off: ${measured.cut.join(', ')})` : ''}`,
    );
    await ui.shot('07b-find-on-a-phone');
    await page.keyboard.press('Escape');
  } finally {
    await page.setViewport(viewport);
  }
}

export async function cleanPath(ui: Ui): Promise<void> {
  const { page } = ui;
  console.log(
    '\nClean path: draft → upload → change request → outputs → diff → comment → approve (incl. impact rule) → verified merge',
  );
  await ui.go('/');
  await ui.waitText('120 Harbor Way Acquisition');
  await ui.shot('01-home');
  await ui.click('workspace-card');
  await ui.waitText('Harbor Way Acquisition Model.xlsx');
  await ui.shot('02-workspace-files');
  await ui.click('tab-requests');
  await ui.waitText('Refinance case');
  await ui.shot('03-workspace-change-requests');
  await ui.go('/w/1');
  await ui.clickText('[data-testid="file-row"]', 'Acquisition Model');
  await page.waitForSelector('[data-testid="preview-grid"]');
  await page.waitForSelector('[data-testid="locked-versions"]');
  // the interest rate cell
  await page.click('td[data-k="new:13:2"]');
  await page.waitForSelector('[data-testid="blame"]');
  await ui.waitText('Lender term sheet');
  await ui.shot('04-file-main-locked-version-last-changed-by');
  ok(
    '“Last changed by” shows the change request that set the interest rate; the locked “IC version” is listed',
  );

  await ui.click('start-draft');
  await ui.type('draft-name', '2027 opex budget');
  await ui.click('create-draft');
  await page.waitForFunction(() => location.pathname.startsWith('/d/'));
  await ui.waitText('No changes yet');
  const draftId = ui.idInUrl('/d/');
  const sampleEdit = await api(`/drafts/${draftId}/sample-edit`, 'marcus');
  const edited = Buffer.from(await sampleEdit.arrayBuffer());
  const editedPath = path.join(DATA, 'Harbor Way Model - edited.xlsx');
  writeFileSync(editedPath, edited);
  const stamp = await readStamp(edited, { secret: stampKey() });
  assert(
    stamp?.stamp.label.startsWith('Main version 4'),
    'the downloaded copy carries a version stamp (Main version 4)',
  );
  assert(stamp?.verified === true, 'the stamp is signed with this installation’s key');
  await ui.upload('upload-input', editedPath);
  await ui.type('upload-message', 'Opex to the 2027 budget; reserves now grow with inflation');
  await ui.click('upload-submit');
  await ui.waitText('cells changed');
  await page.waitForSelector('[data-testid="impact-panel"]');
  const summary = await ui.textOf('[data-testid="draft-summary"]');
  assert(/1 input, 5 formulas/.test(summary), `draft summary after upload: “${summary}”`);
  await ui.shot('05-draft-after-upload-with-outputs');

  await ui.click('ask-review');
  await ui.type('cr-title', 'Opex to 2027 budget ($11.40/SF) and inflation-linked reserves');
  await ui.type(
    'cr-description',
    'Property manager’s 2027 budget came in at $11.40/SF. Capital reserves now grow with expense inflation instead of staying flat.',
  );
  await ui.click('open-cr');
  await page.waitForFunction(() => location.pathname.startsWith('/cr/'));
  await page.waitForSelector('[data-testid="summary-card"]');
  await ui.waitText('all passing');
  const crId = ui.idInUrl('/cr/');
  const opened = await json<ChangeRequestJson>(`/change-requests/${crId}`);
  const outputRows = opened.impact?.rows;
  const irr = outputRows?.[0];
  assert(
    outputRows?.length === 5 && irr?.label === 'Levered IRR',
    `outputs panel: IRR ${irr?.before.text} → ${irr?.after.text} (${irr?.deltaText})`,
  );
  await ui.shot('06-change-request-outputs-and-checks', true);

  await ui.click('tab-changes');
  await page.waitForSelector('[data-testid="diff-grid"]');
  await ui.shot('07-diff-overview');
  await findBarOnAPhone(ui);
  await ui.clickText('[data-testid="change-item"]', 'Operating expenses');
  await page.waitForSelector('[data-testid="inspector"]');
  await ui.type(
    'new-comment',
    'Is this the budget the property manager sent on 20 Nov, or the draft from October?',
  );
  await ui.click('post-comment');
  await page.waitForSelector('[data-testid="thread"]');
  // the button goes disabled with the box emptied: focus goes back to the box, not to the page (review of B5)
  const focusInBox = await page
    .waitForFunction(() => document.activeElement?.matches('[data-testid="new-comment"]'), {
      timeout: 3000,
    })
    .then(() => true)
    .catch(() => false);
  assert(focusInBox, 'after posting a comment, focus is back in the comment box');
  await ui.shot('08-diff-cell-comment');
  await ui.clickText('[data-testid="change-item"]', 'Capital reserves');
  await ui.waitText('BEFORE');
  await ui.shot('09-diff-formula-change');
  await ui.clickText('[data-testid="recalc-toggle"]', 'recalculated');
  await ui.shot('10-diff-recalculated');

  assert(
    (await page.$('[data-testid="approve"]')) === null,
    'the author does not get an Approve button on their own request',
  );
  // a review names the draft version it was of; the author's is refused all the same
  const shown = await json<ChangeRequestJson>(`/change-requests/${crId}`);
  const selfApprove = await attempt(`/change-requests/${crId}/reviews`, 'marcus', {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ state: 'approved', versionId: shown.head.id }),
  });
  assert(selfApprove.status === 403, 'the server refuses self-approval (403)');

  await ui.approveAs('elena', crId);
  const approved = await json<ChangeRequestJson>(`/change-requests/${crId}`);
  // a key output that moves past the workspace's threshold also needs the named partner's approval
  if (approved.rule?.triggered?.length) {
    await page.waitForSelector('[data-testid="rule-row"]');
    await ui.approveAs('sarah', crId);
  }
  await ui.mergeEnabled();
  await ui.shot('11-approved-ready-to-merge', true);
  await ui.click('merge-button');
  await ui.waitText('Merged into Main as version');
  await page.waitForSelector('[data-testid="merge-verified"]');
  await ui.shot('12-merged-and-verified', true);
  const file = await json<FileJson>('/files/1');
  const merged = file.versions[0];
  assert(
    merged.cr?.id === crId,
    `Main version ${merged.number} links back to change request #${merged.cr?.number}`,
  );
  assert(
    merged.writeMode === 'copy',
    'Main had not moved, so the reviewed draft bytes became Main unchanged',
  );
  await ui.go('/f/1');
  await ui.click('tab-history');
  await page.waitForSelector('[data-testid="version-row"]');
  await ui.shot('13-file-version-history');
}
