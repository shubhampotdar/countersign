/**
 * Two tabs of one browser: Priya half writes a comment in the first; in the second, the demo acts
 * as Sarah. Back in the first, the tab finds out (its read on being shown, or the server refusing
 * the post: the tab acts as Priya, who is no longer the one signed in here): nothing is posted,
 * and the page gives way to a notice naming both. Continuing reloads it as Sarah, whose box is empty; Priya, back, finds her
 * words still kept. Every control used is reached from the keyboard as well as the pointer.
 */
import { json } from '../api';
import { assert, ok } from '../harness';
import { Ui } from '../ui';
import { asPerson, editCell, openRequest, startDraft } from '../workflow';

const WORDS = 'Two tabs: half a thought from Priya';
const priya = asPerson('priya');

/** A request of Priya's own, so the comment box is hers whatever earlier flows left. */
async function priyasRequest(): Promise<number> {
  const draftId = await startDraft(priya, 1, 'Two tabs');
  await editCell(priya, draftId, 'Assumptions', 'B13', '6.71%');
  return openRequest(priya, draftId, 'Open in two tabs, as two people', ['elena']);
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

  const second = new Ui(await ui.page.browserContext().newPage(), ui.base);
  try {
    await second.go('/');
    await second.switchUser('sarah');
  } finally {
    await second.page.close();
  }

  // coming back to the tab, its one read may find Sarah at once; if not, the post finds her
  await ui.page.bringToFront();
  const post = await ui.page.$('[data-testid="post-comment"]');
  if (post) await post.click().catch(() => undefined);
  await ui.visible('another-person');
  await ui.waitText('This page was Priya');
  await ui.waitText('Continue as Sarah');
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
}
