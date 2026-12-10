/**
 * Key outputs added from the Main view, the impact sign-off rule settings,
 * "what changed since" a locked version, and locking a Main version from the
 * file history.
 */
import { json, type FileJson, type SinceJson } from '../api';
import { assert } from '../harness';
import type { Ui } from '../ui';

export async function outputsAndHistory(ui: Ui): Promise<void> {
  const { page } = ui;
  console.log('\nKey outputs, impact rule settings, locked versions, what changed since');
  // key outputs and the workspace's rules are the owner's to change (PLAN D8)
  await ui.switchUser('elena');
  await ui.go('/f/1');
  await page.waitForSelector('[data-testid="preview-grid"]');
  await ui.clickText('.sheet-tab', 'Returns');
  // average cash-on-cash return
  await page.click('td[data-k="new:14:2"]');
  await ui.click('make-output');
  await ui.type('output-label', 'Average cash-on-cash');
  await ui.click('save-output');
  await ui.waitText('is now a key output');
  await ui.click('tab-outputs');
  await page.waitForSelector('[data-testid="output-row"]');
  assert(
    (await page.$$('[data-testid="output-row"]')).length === 6,
    'a sixth key output was added from the Main view',
  );
  await ui.shot('26-key-outputs');
  await ui.go('/w/1');
  await ui.clickText('.tab', 'Settings');
  await page.waitForSelector('[data-testid="rule-bps"]');
  await ui.shot('27-rules-impact-sign-off');

  const icVersion = (await json<FileJson>('/files/1')).versions.find(
    (version) => version.tag === 'IC version',
  );
  if (!icVersion) throw new Error('The model has no version tagged “IC version”');
  await ui.go('/f/1');
  await ui.click(`since-${icVersion.id}`);
  await page.waitForSelector('[data-testid="since-crs"]');
  await ui.waitText('What changed since');
  const since = await json<SinceJson>(`/files/1/since/${icVersion.id}`);
  assert(
    since.crs.length >= 5 && since.impact.rows.length === 6,
    `“What changed since IC version”: ${since.crs.length} change requests merged since; ${since.diff.summary}`,
  );
  await ui.shot('28-what-changed-since-ic-version');

  await ui.go('/f/1');
  await ui.click('tab-history');
  const newest = (await json<FileJson>('/files/1')).versions[0];
  await ui.click(`lock-${newest.number}`);
  await ui.type('lock-name', 'Sent to lender 26 Nov');
  await ui.click('lock-save');
  await ui.waitText('locked as');
  assert(
    (await json<FileJson>('/files/1')).versions[0].locked,
    'a Main version was named and locked from the history',
  );
}
