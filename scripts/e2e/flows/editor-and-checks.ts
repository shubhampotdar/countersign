/**
 * The in-browser editor, which patches the file losslessly, and an upload with
 * a mistake whose failing check blocks the merge.
 */
import { writeFileSync } from 'node:fs';
import path from 'node:path';
import {
  api,
  hasChart,
  json,
  post,
  rawVersion,
  type DraftJson,
  type MergePreviewJson,
} from '../api';
import { DATA, assert } from '../harness';
import type { Ui } from '../ui';

export async function editorAndChecks(ui: Ui): Promise<void> {
  const { page } = ui;
  console.log('\nIn-browser editor and checks');
  await ui.switchUser('priya');
  await ui.go('/f/1');
  await ui.click('start-draft');
  await ui.type('draft-name', 'Rent growth sensitivity');
  await ui.click('create-draft');
  await ui.waitText('No changes yet');
  await ui.click('edit-in-browser');
  await page.waitForSelector('[data-testid="editor-grid"]');
  // the rent growth input
  await page.click('td[data-k="new:18:2"]');
  await ui.type('formula-input', '3.5%');
  await page.keyboard.press('Enter');
  await ui.type('edit-message', 'Rent growth 3.5% (broker survey)');
  await ui.shot('30-in-browser-editor');
  await ui.click('save-edits');
  await page.waitForFunction(() => /^\/d\/\d+$/.test(location.pathname));
  await ui.waitText('cells changed');
  const summary = await ui.textOf('[data-testid="draft-summary"]');
  assert(/1 input/.test(summary), `editor saved a new version: “${summary}”`);
  const draftId = ui.idInUrl('/d/');
  const draft = await json<DraftJson>(`/drafts/${draftId}`);
  assert(
    draft.versions[0].write_mode === 'patch' && (await hasChart(await rawVersion(draft.head.id))),
    'the browser edit patched the file; the chart is intact',
  );

  const sampleEdit = await api(`/drafts/${draftId}/sample-edit?mistake=1`, 'priya');
  const withMistake = Buffer.from(await sampleEdit.arrayBuffer());
  const withMistakePath = path.join(DATA, 'Harbor Way Model - with a mistake.xlsx');
  writeFileSync(withMistakePath, withMistake);
  await ui.upload('upload-input', withMistakePath);
  await ui.type('upload-message', 'Updated budget');
  await ui.click('upload-submit');
  await ui.waitText('formula');
  await ui.click('ask-review');
  await ui.type('cr-title', 'Rent growth 3.5% and 2027 budget');
  await ui.click('open-cr');
  await page.waitForSelector('[data-testid="checks-card"]');
  await ui.waitText('failing');
  await ui.shot('31-failing-check-blocks-merge', true);
  const preview = await post<MergePreviewJson>(
    `/change-requests/${page.url().split('/cr/')[1]}/merge-preview`,
    {},
  );
  assert(
    preview.blockers.some((blocker) => /check/.test(blocker)),
    `merge blocked: ${preview.blockers.join(' ')}`,
  );
}
