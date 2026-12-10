/**
 * A page that is out of date when someone acts on it, on the demo: each 409 the server gives for
 * that, reached from the screen and answered in words with a way on. Someone else adds a version
 * while a review is being written (`head_moved`); the change request is closed meanwhile
 * (`request_not_open`); the draft is closed (`draft_not_active`); review is asked for twice
 * (`already_exists`); the same file is uploaded again (`unchanged`); and someone else's new version
 * stops the approvals counting before the merge (`merge_blocked`). The rest (`main_moved` and
 * `head_moved` while a merge is being prepared, `unresolved_conflicts`, `self_check_failed`,
 * `copy_expired`) happen only inside the server's own steps or after an hour, and are covered by
 * the component tests.
 */
import { writeFileSync } from 'node:fs';
import path from 'node:path';
import { api } from '../api';
import { DATA, assert, ok } from '../harness';
import type { Ui } from '../ui';
import { approve, asPerson, editCell, openRequest, startDraft } from '../workflow';

const HARBOR_WAY_MODEL = 1;
const marcus = asPerson('marcus');
const sarah = asPerson('sarah');
const elena = asPerson('elena');

/**
 * A draft of Marcus's on the model with one version, B13 set to `rate`: a rate no other flow
 * writes, so it is never Main's own by now (that edit would be "unchanged").
 */
async function marcusDraft(name: string, rate: string): Promise<number> {
  const draftId = await startDraft(marcus, HARBOR_WAY_MODEL, name);
  await editCell(marcus, draftId, 'Assumptions', 'B13', rate);
  return draftId;
}

/** A workbook the demo makes from the draft's newest version, with one more change in it. */
async function editedCopy(draftId: number, name: string): Promise<string> {
  const made = await api(`/drafts/${draftId}/sample-edit`, 'marcus');
  const file = path.join(DATA, name);
  writeFileSync(file, Buffer.from(await made.arrayBuffer()));
  return file;
}

/** Chooses `file` in the draft page's upload card and sends it. */
async function uploadOnPage(ui: Ui, file: string, message: string): Promise<void> {
  await ui.upload('upload-input', file);
  await ui.type('upload-message', message);
  await ui.click('upload-submit');
}

async function reviewOutdated(ui: Ui): Promise<void> {
  const draftId = await marcusDraft('Stale review', '6.11%');
  const crId = await openRequest(marcus, draftId, 'Reviewed while it moves', ['elena']);
  await ui.switchUser('elena');
  await ui.go(`/cr/${crId}`);
  await ui.click('approve');
  await ui.visible('submit-review');
  // Marcus saves a newer version while Elena's review is open
  await editCell(marcus, draftId, 'Assumptions', 'B13', '6.12%');
  await ui.click('submit-review');
  await ui.waitText('Show the newer version');
  ok('a review of a version that is no longer the newest offers the newer version (head_moved)');
  await ui.click('review-reload');

  await ui.click('approve');
  await ui.visible('submit-review');
  await marcus(`/change-requests/${crId}/close`, { method: 'POST' });
  await ui.click('submit-review');
  await ui.waitText('This change request is not open.');
  await ui.waitText('Load the page again');
  ok(
    'a review of a change request closed meanwhile says so and offers to load the page again (request_not_open)',
  );
}

async function draftOutdated(ui: Ui): Promise<void> {
  const draftId = await marcusDraft('Asked twice', '6.13%');
  await ui.switchUser('marcus');
  await ui.go(`/d/${draftId}`);
  await ui.visible('ask-review');
  // the same draft's review is asked for in another tab
  await openRequest(marcus, draftId, 'Asked in another tab', []);
  await ui.click('ask-review');
  await ui.type('cr-title', 'Asked here too');
  await ui.click('open-cr');
  await ui.waitText('This draft already has an open change request.');
  ok('asking for review a second time says the draft already has one (already_exists)');

  const twice = await marcusDraft('Same file twice', '6.14%');
  const copy = await editedCopy(twice, 'Harbor Way Model - sent twice.xlsx');
  await ui.go(`/d/${twice}`);
  await uploadOnPage(ui, copy, 'First upload');
  await ui.waitText('version 2');
  await ui.go(`/d/${twice}`);
  await uploadOnPage(ui, copy, 'The same file again');
  await ui.waitText('This file is identical to the latest version of the draft.');
  ok('uploading the same file again says it is identical, and adds nothing (unchanged)');

  const closing = await marcusDraft('Closed meanwhile', '6.16%');
  const late = await editedCopy(closing, 'Harbor Way Model - too late.xlsx');
  await ui.go(`/d/${closing}`);
  // the file input is hidden behind its button: wait for it to be there, not seen
  await ui.page.waitForSelector('[data-testid="upload-input"]');
  await marcus(`/drafts/${closing}/close`, { method: 'POST' });
  await uploadOnPage(ui, late, 'Too late');
  await ui.waitText('This draft has already been merged or closed.');
  ok('a version for a draft closed meanwhile says the draft is closed (draft_not_active)');
}

async function mergeOutdated(ui: Ui): Promise<void> {
  const draftId = await marcusDraft('Approval goes stale', '6.77%');
  const crId = await openRequest(marcus, draftId, 'Approved, then changed by someone else', [
    'elena',
  ]);
  await approve(elena, crId);
  // the rate moves the IRR by more than 50 bps, which needs Sarah's sign-off as well
  await approve(sarah, crId);
  await ui.switchUser('marcus');
  await ui.go(`/cr/${crId}`);
  await ui.mergeEnabled();
  // an owner adds a version after approving: approvals stop counting, whatever the setting says
  await editCell(elena, draftId, 'Assumptions', 'B13', '6.78%');
  await ui.click('merge-button');
  await ui.waitText('approval');
  const text = await ui.textOf('body');
  assert(
    !text.includes('Merged into Main'),
    'a merge whose approval stopped counting meanwhile is refused, with the rule that is not met (merge_blocked)',
  );
  await ui.shot('49-merge-blocked-meanwhile');
}

export async function stalePages(ui: Ui): Promise<void> {
  console.log('\nPages out of date when someone acts on them');
  // the person menu is in the app's top bar, so the flow starts in the app
  await ui.go('/');
  await reviewOutdated(ui);
  await draftOutdated(ui);
  await mergeOutdated(ui);
}
