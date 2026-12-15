/**
 * Answers to the editor's save (a keyed write) that are not the server's, as a browser really gets
 * them, staged by holding the browser's requests:
 * - a redirect to a sign-in page (a proxy whose session lapsed), for the save and for every ask
 *   about it: the page says it cannot tell, with Check again; once the server can be asked, Check
 *   again says it has not gone through so far, and the edits are still there;
 * - a body cut off, for a save the server did: the page finds out it went through; one version;
 * - 409 signed_in_as_another (someone else signed in from another tab): the tab stops, says so,
 *   and no version is made.
 */
import type { HTTPRequest } from 'puppeteer-core';
import { USER_HEADER } from '../../../src/shared/api/common';
import { json, type DraftJson } from '../api';
import { assert, ok, sleep } from '../harness';
import type { Ui } from '../ui';
import { asPerson, startDraft } from '../workflow';

const priya = asPerson('priya');
const SAVE = /\/api\/drafts\/\d+\/edits$/;
/** every ask the page makes before it gives up, with the pauses between them */
const GIVES_UP_MS = 120_000;

type Staged = 'sign-in-redirect' | 'cut-off' | 'another-person';

async function versionCount(draftId: number): Promise<number> {
  return (await json<DraftJson>(`/drafts/${draftId}`, 'priya')).versions.length;
}

/** The save sent on to the server from here, as the browser sent it. */
async function sendOn(ui: Ui, request: HTTPRequest): Promise<void> {
  const cookies = await ui.page.browserContext().cookies();
  const response = await fetch(request.url(), {
    method: 'POST',
    headers: {
      ...request.headers(),
      cookie: cookies.map((c) => `${c.name}=${c.value}`).join('; '),
    },
    body: request.postData() ?? null,
  });
  assert(response.ok, `the save sent on from the test was done (${response.status})`);
}

interface Stage {
  /** the server can be asked about the save again */
  stopRedirecting: () => void;
  done: () => Promise<void>;
}

/** Holds the browser's requests while `staged` answers the save. */
async function stage(ui: Ui, staged: Staged): Promise<Stage> {
  const { page } = ui;
  let redirecting = staged === 'sign-in-redirect';
  const onRequest = (request: HTTPRequest): void => {
    const url = request.url();
    const isSave = request.method() === 'POST' && SAVE.test(url);
    const isAsk = url.includes('/api/idempotency/');
    if ((isSave || isAsk) && redirecting) {
      void request.respond({ status: 302, headers: { location: '/signin' } });
      return;
    }
    if (isSave && staged === 'cut-off') {
      void (async () => {
        await sendOn(ui, request);
        // what arrives is the start of the answer only
        await request.respond({
          status: 201,
          contentType: 'application/json',
          body: '{"version": {"id": ',
        });
      })();
      return;
    }
    if (isSave && staged === 'another-person') {
      void request.respond({
        status: 409,
        contentType: 'application/json',
        headers: { [USER_HEADER]: 'marcus' },
        body: JSON.stringify({
          error: 'Someone else is signed in in this browser now.',
          code: 'signed_in_as_another',
          requestId: 'staged',
        }),
      });
      return;
    }
    void request.continue();
  };
  await page.setRequestInterception(true);
  page.on('request', onRequest);
  return {
    stopRedirecting: () => {
      redirecting = false;
    },
    done: async () => {
      page.off('request', onRequest);
      await page.setRequestInterception(false);
    },
  };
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

const messageNow = (ui: Ui): Promise<string> =>
  ui.page.$eval('[data-testid="edit-message"]', (input) => (input as HTMLInputElement).value);

export async function oddAnswers(ui: Ui): Promise<void> {
  console.log(
    '\nAnswers that are not the server’s: a sign-in redirect, a cut-off body, another person',
  );
  const { page } = ui;
  await ui.go('/');
  await ui.switchUser('priya');

  let staged = await stage(ui, 'sign-in-redirect');
  try {
    const draftId = await editAndSave(ui, 'Odd answer: sign-in redirect', '3.71%');
    await page.waitForSelector('[data-testid="save-unknown"]', { timeout: GIVES_UP_MS });
    staged.stopRedirecting();
    const [checkAgain] = await page.$$('xpath/.//button[contains(., "Check again")]');
    assert(checkAgain, 'a save answered by a sign-in page says it cannot tell, with Check again');
    await checkAgain.click();
    await page.waitForSelector('[data-testid="save-not-made"]', { timeout: 30000 });
    assert(
      (await messageNow(ui)).includes('sign-in redirect') && (await versionCount(draftId)) === 0,
      'Check again, once the server can be asked: not gone through so far, and the edits are still there',
    );
  } finally {
    await staged.done();
  }
  ok('a save redirected to a sign-in page: “cannot tell”, then Check again says what is so');

  staged = await stage(ui, 'cut-off');
  try {
    const draftId = await editAndSave(ui, 'Odd answer: cut-off body', '3.72%');
    await page.waitForFunction(() => /^\/d\/\d+$/.test(location.pathname), {
      timeout: GIVES_UP_MS,
    });
    // give a second save, if one were sent, time to land
    await sleep(1000);
    assert(
      (await versionCount(draftId)) === 1,
      'a save done whose answer was cut off: the page finds it went through and leaves the editor; one version',
    );
  } finally {
    await staged.done();
  }

  staged = await stage(ui, 'another-person');
  try {
    const draftId = await editAndSave(ui, 'Odd answer: another person', '3.73%');
    await page.waitForSelector('[data-testid="another-person"]', { timeout: 30000 });
    assert(
      (await versionCount(draftId)) === 0,
      'a save refused because someone else signed in (409 signed_in_as_another): the tab stops and says so; no version',
    );
  } finally {
    await staged.done();
  }
  // the session is still Priya's: loading the page again takes the tab up again
  await page.reload({ waitUntil: 'networkidle0' });
}
