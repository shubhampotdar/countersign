/**
 * The conflict path on the workbook (#4, Refinance case): decisions taken on
 * the resolution screen with the key outputs updating live, the merged file
 * re-opened, and the evidence pack that records who decided what.
 */
import { parseXlsx } from '../../../src/engine';
import {
  api,
  hasChart,
  json,
  post,
  rawVersion,
  sha256,
  type EvidenceJson,
  type FileJson,
  type MergePreviewJson,
} from '../api';
import { assert, ok } from '../harness';
import { cellAt, findCell, sheetNamed } from '../models';
import type { Ui } from '../ui';

/** The rate typed as the decision on the interest rate conflict. */
const DECIDED_RATE = '6.15%';
// a recalculated IRR outside this band means the merged model did not recalculate sensibly
const PLAUSIBLE_IRR = { min: 0.05, max: 0.3 };

/** The interest rate, Assumptions!B13, which the typed decision writes. */
const RATE_CELL = { sheet: 'Assumptions', r: 13, c: 2 };

/**
 * Presses a button scrolled to the middle of the screen: scrolled only into view, it sits at the
 * foot, under the merge page's footer kept in view there, which takes the press instead.
 */
async function pressMidScreen(ui: Ui, testId: string): Promise<void> {
  await ui.page.$eval(`[data-testid="${testId}"]`, (button) =>
    button.scrollIntoView({ block: 'center' }),
  );
  await ui.click(testId);
}

/**
 * "The merged file" before merging (R1): the decided rate is in the merged sheet, outlined as the
 * person's decision. Closed again after, so the merge below is reached by Tab as before.
 */
async function decidedInMergedFile(ui: Ui): Promise<void> {
  const { page } = ui;
  await pressMidScreen(ui, 'merged-preview-open');
  // drawn, refused or failed: whichever it is, its own words say why when it is not drawn
  const ended = await page
    .waitForFunction(
      () =>
        document
          .querySelector('[data-testid="merged-preview"]')
          ?.querySelector(
            '[data-testid="diff-grid"], [data-testid="merged-preview-refused"], [role="alert"]',
          ) != null,
    )
    .then(
      () => true,
      () => false,
    );
  const drawn = await page.$('[data-testid="merged-preview"] [data-testid="diff-grid"]');
  const said = await page.$eval('[data-testid="merged-preview"]', (el) => el.textContent ?? '');
  assert(ended && drawn !== null, `the merged file is drawn as a diff: “${said.slice(0, 400)}”`);
  // another sheet may be shown first: the one with the rate is asked for by its tab
  const onTab = await page.evaluate((sheet) => {
    const tab = [...document.querySelectorAll('[data-testid="merged-preview-sheets"] button')].find(
      (button) => button.textContent?.startsWith(`${sheet} (`),
    );
    if (tab instanceof HTMLElement && tab.getAttribute('aria-current') !== 'true') tab.click();
    return tab !== undefined;
  }, RATE_CELL.sheet);
  const cell = `[data-testid="merged-preview"] td[data-k="new:${RATE_CELL.r}:${RATE_CELL.c}"]`;
  await page.waitForFunction(
    (selector) => document.querySelector(selector)?.classList.contains('decided') ?? false,
    {},
    cell,
  );
  const shown = await page.$eval(cell, (td) => td.textContent ?? '');
  assert(
    shown.includes(DECIDED_RATE) && shown.includes('(your decision)'),
    `the merged file shows the decided rate on ${RATE_CELL.sheet}${onTab ? ' (its tab)' : ''}, marked as your decision: “${shown}”`,
  );
  await ui.shot('16b-merged-file-preview', true);
  await pressMidScreen(ui, 'merged-preview-open');
}

/** Presses Tab until focus is on the element `selector` finds, as someone without a mouse would. */
async function tabTo(ui: Ui, selector: string): Promise<void> {
  const MOST_TABS = 80;
  for (let tabs = 0; tabs < MOST_TABS; tabs += 1) {
    await ui.page.keyboard.press('Tab');
    const there = await ui.page.evaluate(
      (wanted) => document.activeElement?.matches(wanted) ?? false,
      selector,
    );
    if (there) return;
  }
  assert(false, `${selector} can be reached with Tab`);
}

export async function conflicts(ui: Ui): Promise<void> {
  const { page } = ui;
  console.log(
    '\nConflict path (#4 Refinance case): live outputs on the resolution screen, decisions, evidence pack',
  );
  await ui.approveAs('sarah', 4);
  await ui.switchUser('priya');
  await ui.go('/cr/4');
  await ui.waitText('conflicts with Main need a decision');
  await ui.shot('15-change-request-with-conflicts', true);
  await ui.click('resolve-conflicts');
  await page.waitForSelector('[data-testid="conflict"]');
  const conflictCards = await page.$$('[data-testid="conflict"]');
  assert(
    conflictCards.length === 2,
    '2 conflicts: Coastal Title row deleted vs edited, interest rate changed on both sides',
  );
  // decided and merged by keyboard alone (review of B5): Tab to each control, Space or Enter on it
  await tabTo(ui, '[data-testid="option-delete"]');
  await page.keyboard.press('Space');
  await ui.waitText('1 of 2 decided');
  await tabTo(ui, '[data-testid="custom-input"]');
  await page.keyboard.type(DECIDED_RATE);
  await ui.waitText('2 of 2 decided');
  await ui.waitText('Outputs after merging with these decisions');
  await decidedInMergedFile(ui);
  const undecided = await post<MergePreviewJson>('/change-requests/4/merge-preview', {}, 'priya');
  const decisions = Object.fromEntries(
    undecided.conflicts.map((conflict) => [
      conflict.id,
      conflict.kind === 'cell' ? `custom:${DECIDED_RATE}` : 'delete',
    ]),
  );
  const decided = await post<MergePreviewJson>(
    '/change-requests/4/merge-preview',
    { resolutions: decisions },
    'priya',
  );
  const irr = decided.impact?.rows[0];
  assert(
    decided.impact?.mode === 'merge' && decided.impact.rows.length === 5,
    `resolution screen shows outputs for the chosen decisions: IRR ${irr?.before.text} → ${irr?.after.text}`,
  );
  await ui.shot('16-conflicts-decided-with-live-outputs', true);
  await tabTo(ui, '[data-testid="complete-merge"]:not([aria-disabled="true"])');
  await page.keyboard.press('Enter');
  await ui.waitText('Merged into Main as version');
  ok('conflicts decided and the merge completed by keyboard alone');
  await page.waitForSelector('[data-testid="merge-verified"]');
  await ui.shot('17-conflicts-merged-and-verified', true);

  const file = await json<FileJson>('/files/1');
  const mergedMainId = file.main.id;
  const merged = await rawVersion(mergedMainId);
  const workbook = await parseXlsx(merged);
  const assumptions = sheetNamed(workbook, 'Assumptions');
  const interestRate = cellAt(assumptions, 13, 2).value as number;
  assert(Math.abs(interestRate - 0.0615) < 1e-12, 'interest rate is the typed decision, 6.15%');
  const loanToValue = cellAt(assumptions, 11, 2).value;
  const exitCap = cellAt(assumptions, 26, 2).value;
  assert(
    loanToValue === 0.65 && exitCap === 0.06,
    'non-conflicting LTV (65%) and exit cap (6.00%) merged automatically',
  );
  const returns = sheetNamed(workbook, 'Returns');
  const irrCell = findCell(returns, (cell) => !!cell.formula?.startsWith('IRR('), 'IRR formula');
  const irrValue = irrCell.value;
  assert(
    typeof irrValue === 'number' && irrValue > PLAUSIBLE_IRR.min && irrValue < PLAUSIBLE_IRR.max,
    `IRR recalculated after merge: ${((irrValue as number) * 100).toFixed(1)}%`,
  );
  assert(
    file.versions[0].writeMode === 'patch' && (await hasChart(merged)),
    'cell-only merge patched Main’s file; chart intact',
  );

  await ui.click('evidence-button');
  await page.waitForSelector('[data-testid="evidence"]');
  await page.waitForSelector('[data-testid="evidence-conflicts"]');
  await ui.shot('18-evidence-pack', true);
  // opened by a press, never by going to it: measured here at a phone’s width and the others, and in print
  await ui.measure('the evidence pack');
  const evidence = await json<EvidenceJson>('/change-requests/4/evidence');
  const mergedBytes = await rawVersion(mergedMainId);
  assert(
    evidence.fileHashes.mergedMain.sha256 === sha256(mergedBytes),
    'evidence: SHA-256 of the merged Main matches the downloaded bytes',
  );
  const partnerReview = evidence.reviews.find((review) => review.reviewer.id === 'sarah');
  assert(
    partnerReview &&
      partnerReview.sha256 === evidence.fileHashes.finalDraftVersion.sha256 &&
      partnerReview.matchesFinalDraft,
    'evidence: the partner’s approval is bound to the SHA-256 of the exact draft version approved',
  );
  assert(
    evidence.conflicts.length === 2 &&
      evidence.conflicts.some(
        (conflict) =>
          conflict.decision === `custom:${DECIDED_RATE}` && conflict.decidedBy.id === 'priya',
      ),
    'evidence: each conflict with its decision and who took it',
  );
  assert(
    evidence.merge.selfCheck.ok &&
      evidence.checks.length >= 3 &&
      evidence.keyOutputImpact?.outputs?.length === 5,
    'evidence: self-check result, checks and key-output impact are included',
  );
  assert(
    evidence.whatChanged.cells.some((cell) => cell.cell === 'B13' && cell.after.value === '6.25%'),
    'evidence: input changes listed with before and after',
  );
  const download = await api('/change-requests/4/evidence?download=1');
  assert(
    /attachment/.test(download.headers.get('content-disposition') ?? ''),
    'evidence downloads as a JSON file',
  );
}
