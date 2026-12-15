/**
 * A reload while the editor says "Still saving": the save's answer was lost, so its outcome is
 * known only to the server, which the page asks again (by the save's idempotency key) once it is
 * back. Both outcomes, staged by holding the browser's requests:
 * - the save never reached the server: the page says it has not gone through so far and keeps the edits, and
 *   saving again makes one version;
 * - the save was done but its answer was lost: the page finds that out and leaves the editor,
 *   and there is one version, not two.
 */
import type { HTTPRequest } from 'puppeteer-core';
import { json, type DraftJson } from '../api';
import { assert, ok, sleep } from '../harness';
import type { Ui } from '../ui';
import { asPerson, startDraft } from '../workflow';

const priya = asPerson('priya');

/** What a held save does with the browser's request: drop it, or send it on from here. */
type Fate = 'never-arrives' | 'done-answer-lost';

async function versionCount(draftId: number): Promise<number> {
  return (await json<DraftJson>(`/drafts/${draftId}`, 'priya')).versions.length;
}

/** Opens the editor on a new draft, types a value and a message, and presses Save. */
async function editAndSave(ui: Ui, name: string, value: string): Promise<number> {
  const draftId = await startDraft(priya, 1, name);
  await ui.go(`/d/${draftId}/edit`);
  await ui.page.waitForSelector('[data-testid="editor-grid"]');
  await ui.page.click('td[data-k="new:18:2"]');
  await ui.type('formula-input', value);
  await ui.page.keyboard.press('Enter');
  await ui.type('edit-message', name);
  await ui.click('save-edits');
  return draftId;
}

async function reloadDuringStillSaving(ui: Ui, fate: Fate, value: string): Promise<number> {
  const { page } = ui;
  let holding = true;
  // the server's answers to "what became of this save?", held while "Still saving" is shown
  const heldAsks: HTTPRequest[] = [];
  const onRequest = (request: HTTPRequest): void => {
    const url = request.url();
    if (holding && request.method() === 'POST' && /\/api\/drafts\/\d+\/edits$/.test(url)) {
      void (async () => {
        if (fate === 'done-answer-lost') {
          // the server does the save, as the browser sent it; the browser never hears back
          const cookies = await page.browserContext().cookies();
          const response = await fetch(url, {
            method: 'POST',
            headers: {
              ...request.headers(),
              cookie: cookies.map((c) => `${c.name}=${c.value}`).join('; '),
            },
            body: request.postData() ?? null,
          });
          assert(response.ok, `the save sent on from the test was done (${response.status})`);
        }
        await request.abort('failed');
      })();
      return;
    }
    if (holding && url.includes('/api/idempotency/')) {
      heldAsks.push(request);
      return;
    }
    void request.continue();
  };
  await page.setRequestInterception(true);
  page.on('request', onRequest);
  let draftId = 0;
  try {
    draftId = await editAndSave(ui, `Lost save: ${fate}`, value);
    await ui.waitText('Still saving');
    // the page loads again while its save's outcome is not known: the held asks go with it
    holding = false;
    await page.reload({ waitUntil: 'domcontentloaded' });
    for (const request of heldAsks) void request.abort('failed').catch(() => undefined);
  } finally {
    page.off('request', onRequest);
    await page.setRequestInterception(false);
  }
  return draftId;
}

export async function lostSave(ui: Ui): Promise<void> {
  console.log('\nA reload while a save is still being answered');
  await ui.go('/');
  await ui.switchUser('priya');

  const notSent = await reloadDuringStillSaving(ui, 'never-arrives', '3.61%');
  await ui.page.waitForSelector('[data-testid="save-not-made"]', { timeout: 30000 });
  const kept = await ui.page.$eval(
    '[data-testid="edit-message"]',
    (input) => (input as HTMLInputElement | HTMLTextAreaElement).value,
  );
  // a new draft has no versions of its own: it starts on Main's
  const versions = await versionCount(notSent);
  assert(
    kept.includes('never-arrives') && versions === 0,
    `a save that never reached the server, then a reload: “not gone through so far”, the edits kept (message “${kept}”, versions ${versions})`,
  );
  await ui.click('save-edits');
  await ui.page.waitForFunction(() => /^\/d\/\d+$/.test(location.pathname), { timeout: 30000 });
  assert((await versionCount(notSent)) === 1, 'saved again: one new version');
  ok('a save that never arrived, reloaded during “Still saving”, is saved once when asked again');

  const done = await reloadDuringStillSaving(ui, 'done-answer-lost', '3.62%');
  await ui.page.waitForFunction(() => /^\/d\/\d+$/.test(location.pathname), { timeout: 30000 });
  // give a second save, if one were sent, time to land
  await sleep(1000);
  assert(
    (await versionCount(done)) === 1,
    'a save done whose answer was lost, then a reload: the page finds it went through and leaves the editor; one version, not two',
  );
}
