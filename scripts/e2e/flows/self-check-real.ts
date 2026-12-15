/**
 * A merge whose written file fails the self-check for real, from three files the engine track
 * made: the draft inserts a column inside an Excel table whose calculated formula names cells by
 * address, which cannot be patched, and the rebuilt file drops the table that another formula
 * uses. The request page says so before anyone presses Merge (the preview runs the self-check),
 * with the engine's problem and its way through; a merge sent anyway is refused as blocked in the
 * same words, before anything is written. The timeline's and evidence pack's "merge refused"
 * entries come only from a check that fails at merge time after the preview's passed, which these
 * files cannot reach: the component tests cover them with the engine's answer.
 */
import path from 'node:path';
import { attempt } from '../api';
import { assert, ok } from '../harness';
import type { Ui } from '../ui';
import {
  addFile,
  approve,
  asPerson,
  changeMain,
  getJson,
  openRequest,
  startDraft,
  upload,
} from '../workflow';

const FILES = path.resolve('tests/web/fixtures/self-check-fails');
const HARBOR_WAY = 1;
/** what the engine says of this merge (tests/web/fixtures/engine-self-check-failed.json) */
const PROBLEM = 'S1!C5: Table1[Amt] names no table of the workbook';
const WAY =
  'Inserting or deleting columns inside the table “Table1” on “S1” cannot be merged by Countersign yet.';
const marcus = asPerson('marcus');
const elena = asPerson('elena');

export async function selfCheckReal(ui: Ui): Promise<void> {
  console.log('\nA merge that fails its self-check, from real files');
  const file = await addFile(marcus, HARBOR_WAY, path.join(FILES, '1-starting-point.xlsx'));
  // the draft starts from the starting point, before Main moves on
  const draftId = await startDraft(marcus, file.id, 'Insert a column');
  await upload(marcus, draftId, path.join(FILES, '3-draft-column-inserted.xlsx'));
  await changeMain(marcus, elena, file.id, path.join(FILES, '2-main.xlsx'), 'Main moves on');
  const crId = await openRequest(marcus, draftId, 'A column inserted by the draft', ['elena']);
  await approve(elena, crId);

  // the person switcher is in the top bar of any page
  await ui.go('/');
  await ui.switchUser('marcus');
  await ui.go(`/cr/${crId}`);
  await ui.waitText(PROBLEM, 60_000);
  await ui.waitText(WAY);
  const held = await ui.page.$eval(
    '[data-testid="merge-button"]',
    (button) => (button as HTMLButtonElement).disabled,
  );
  assert(held, 'Merge is held while the merged file would fail its self-check');
  ok(
    'the request page says the self-check fails, with the engine’s problem and way through, before Merge',
  );
  await ui.shot('self-check-real-request');

  // sent anyway, as an older page would: the rules run the same self-check first, so it is refused
  // as blocked, in the same words, before anything is written (no refused attempt is recorded)
  const cr = await getJson<{ head: { id: number }; main: { id: number } }>(
    marcus,
    `/change-requests/${crId}`,
  );
  const refused = await attempt(`/change-requests/${crId}/merge`, 'marcus', {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify({
      resolutions: {},
      mainVersionId: cr.main.id,
      draftVersionId: cr.head.id,
    }),
  });
  const body = (await refused.json()) as { reason?: string; blockers?: string[] };
  assert(
    refused.status === 409 &&
      body.reason === 'merge_blocked' &&
      (body.blockers ?? []).some((b) => b.includes(PROBLEM) && b.includes(WAY)),
    `a merge sent anyway is refused with the self-check's words (got ${refused.status} ${body.reason ?? ''})`,
  );
  const after = await getJson<{ main: { id: number } }>(marcus, `/change-requests/${crId}`);
  assert(after.main.id === cr.main.id, 'Main is not changed by the refused merge');
  ok('a merge sent anyway is refused before writing, in the same words, and Main is unchanged');
}
