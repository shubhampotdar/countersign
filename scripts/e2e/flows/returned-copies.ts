/**
 * Copies that come back from outside: the tenant's stamped copy of the lease,
 * placed exactly and opened as a change request against what was sent, and
 * the lender's unstamped copy of the model, matched by content as a guess.
 */
import path from 'node:path';
import { json, type DraftJson } from '../api';
import { DEMO, assert, ok } from '../harness';
import type { Ui } from '../ui';

export async function returnedCopies(ui: Ui): Promise<void> {
  const { page } = ui;
  console.log('\nReturned copies: the tenant’s stamped copy, the lender’s unstamped copy');
  await ui.go('/f/2');
  await ui.click('place-copy');
  await ui.upload('place-input', path.join(DEMO, 'Office Lease - tenant comments.docx'));
  await page.waitForSelector('[data-testid="place-result"]');
  await ui.waitText('This copy was downloaded from Main version 2 (Sent to tenant)');
  await ui.shot('23-returned-copy-recognised');
  ok('a stamped copy is placed exactly: “downloaded from Main version 2 (Sent to tenant)”');
  await ui.type('place-message', 'Tenant’s counsel comments, received 24 Nov');
  await ui.click('place-open');
  await page.waitForFunction(() => location.pathname.startsWith('/d/'));
  await page.waitForSelector('[data-testid="draft-summary"]');
  await ui.waitText('2 paragraphs changed');
  const draft = await json<DraftJson>(`/drafts/${ui.idInUrl('/d/')}`);
  assert(
    draft.base.number === 2 && draft.mainMoved,
    `the new draft starts from exactly what was sent (Main v${draft.base.number}) although Main is now v${draft.mainVersion.number}`,
  );
  await ui.click('ask-review');
  await ui.type('cr-title', 'Tenant comments on the version sent 13 Nov');
  await ui.click('open-cr');
  await page.waitForSelector('[data-testid="merge-box"]');
  await ui.waitText('No conflicts with Main');
  await ui.shot('24-returned-copy-change-request', true);
  ok(
    'the returned copy is a change request against what was sent, and combines cleanly with later changes on Main',
  );

  await ui.go('/f/1');
  await ui.click('place-copy');
  await ui.upload('place-input', path.join(DEMO, 'Harbor Way Model - from lender.xlsx'));
  await page.waitForSelector('[data-testid="place-result"]');
  await ui.waitText('No version stamp in this file. Best guess');
  await ui.shot('25-unstamped-copy-best-guess');
  ok('an unstamped copy is matched to the closest version by content, stated as a guess');
  await page.keyboard.press('Escape');
}
