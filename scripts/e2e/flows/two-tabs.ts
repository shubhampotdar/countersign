/**
 * Two tabs of one browser: Priya half writes a comment in the first; in the second, the demo acts
 * as Sarah. Back in the first, the tab finds out (its read on being shown, or the server refusing
 * the post: the tab acts as Priya, who is no longer the one signed in here): nothing is posted,
 * and a notice over the page (kept behind it, scrolled where it was) names both. Continuing reloads
 * it as Sarah, whose box is empty; Priya, back, finds her words still kept. Every control used is reached from the keyboard as well as the pointer.
 */
import { json } from '../api';
import { assert, ok } from '../harness';
import { Downloads } from '../downloads';
import { Ui } from '../ui';
import { isKind } from '../../../src/engine/browser';
import { asPerson, editCell, openRequest, startDraft } from '../workflow';

const WORDS = 'Two tabs: half a thought from Priya';
const priya = asPerson('priya');

/** A request of Priya's own, so the comment box is hers whatever earlier flows left. */
async function priyasRequest(): Promise<number> {
  const draftId = await startDraft(priya, 1, 'Two tabs');
  await editCell(priya, draftId, 'Assumptions', 'B13', '6.71%');
  return openRequest(priya, draftId, 'Open in two tabs, as two people', ['elena']);
}

/** In a second tab of the same browser, the demo acts as `person`. */
async function signInElsewhere(ui: Ui, person: string): Promise<void> {
  const second = new Ui(await ui.page.browserContext().newPage(), ui.base);
  try {
    await second.go('/');
    await second.switchUser(person);
  } finally {
    await second.page.close();
  }
}

/**
 * Download from a tab left behind: no copy is saved stamped for the new person; the tab gives way
 * to the notice. The download goes through the app (as the tab's person), not a plain link.
 */
async function downloadLeftBehind(ui: Ui): Promise<void> {
  await ui.go('/');
  await ui.switchUser('priya');
  const draftId = await startDraft(priya, 1, 'Two tabs, downloaded');
  await ui.go(`/d/${draftId}`);
  const downloads = await Downloads.catchOn(ui.page);
  const before = downloads.names();
  await ui.click('download-latest');
  const own = await downloads.next(before);
  assert(isKind(own.name, 'xlsx'), 'Download latest saves the workbook, for the tab’s own person');

  await signInElsewhere(ui, 'sarah');
  await ui.page.bringToFront();
  const now = downloads.names();
  // the read on being shown may find Sarah first, and the button is gone; if not, the click does
  const button = await ui.page.$('[data-testid="download-latest"]');
  if (button) await button.click().catch(() => undefined);
  await ui.visible('another-person');
  assert(
    await downloads.nothingAfter(now, 2000),
    'Download in a tab left behind saves no copy; the tab says who is signed in now',
  );
  await Promise.all([
    ui.page.waitForNavigation({ waitUntil: 'networkidle0' }),
    ui.click('another-person-reload'),
  ]);
  await ui.switchUser('priya');
}

async function boxValue(ui: Ui): Promise<string> {
  await ui.visible('new-comment');
  return ui.page.$eval('[data-testid="new-comment"]', (box) => (box as HTMLTextAreaElement).value);
}

export async function twoTabs(ui: Ui): Promise<void> {
  console.log('\nTwo tabs, and another person signed in from the second');
  await ui.go('/');
  await ui.switchUser('priya');
  const request = await priyasRequest();
  await ui.go(`/cr/${request}`);
  await ui.type('new-comment', WORDS);
  // scrolled down to the comment box and its Post button (pressed below, which scrolls nothing
  // once it is in view): the notice must not lose that place
  await ui.page.$eval('[data-testid="post-comment"]', (post) =>
    post.scrollIntoView({ block: 'end' }),
  );
  const scrolled = await ui.page.evaluate(() => window.scrollY);

  await signInElsewhere(ui, 'sarah');

  // coming back to the tab, its one read may find Sarah at once; if not, the post finds her
  await ui.page.bringToFront();
  const post = await ui.page.$('[data-testid="post-comment"]');
  if (post) await post.click().catch(() => undefined);
  await ui.visible('another-person');
  await ui.waitText('This page was Priya');
  await ui.waitText('Continue as Sarah');
  const scrolledNow = await ui.page.evaluate(() => window.scrollY);
  assert(
    scrolledNow === scrolled,
    `the notice is over the page, which stays scrolled where it was (${scrolled} px, now ${scrolledNow} px)`,
  );
  const typedNow = await boxValue(ui);
  assert(typedNow === WORDS, `behind the notice, the typing is kept (“${typedNow}”)`);
  const seen = JSON.stringify(await json(`/change-requests/${request}`, 'priya'));
  assert(!seen.includes(WORDS), 'the comment from the tab left behind was not posted');
  ok('a tab left behind by a sign-in in another tab posts nothing and says who is signed in now');

  // keyboard: the one way on is reached and pressed without the pointer
  await ui.page.focus('[data-testid="another-person-reload"]');
  await Promise.all([
    ui.page.waitForNavigation({ waitUntil: 'networkidle0' }),
    ui.page.keyboard.press('Enter'),
  ]);
  await ui.go(`/cr/${request}`);
  assert((await boxValue(ui)) === '', 'continued as Sarah: Priya’s words are not in her box');
  await ui.switchUser('priya');
  await ui.go(`/cr/${request}`);
  assert((await boxValue(ui)) === WORDS, 'Priya, back on this browser, finds her words kept');
  ok('what was typed stays kept for the person who typed it');
  await downloadLeftBehind(ui);
}
