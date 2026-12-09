/** Comparing two files dropped on the home page, with no workspace involved. */
import path from 'node:path';
import { DEMO, assert } from '../harness';
import type { Ui } from '../ui';

export async function compareTwoFiles(ui: Ui): Promise<void> {
  console.log('\nCompare two files (no workspace)');
  await ui.go('/');
  await ui.click('home-compare');
  await ui.upload('compare-a', path.join(DEMO, 'Harbor Way Model - as sent.xlsx'));
  await ui.upload('compare-b', path.join(DEMO, 'Harbor Way Model - edited.xlsx'));
  await ui.page.waitForSelector('[data-testid="compare-result"]');
  const summary = await ui.textOf('[data-testid="compare-summary"]');
  assert(/1 input, 5 formulas/.test(summary), `compare page: “${summary}”`);
  await ui.shot('29-compare-two-files');
}
