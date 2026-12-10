/**
 * Working with others, on the demo: a file's default reviewers, chosen by name and asked on every
 * change request after; a mention written by picking a person, shown as their name, and reaching
 * them as a notification the top bar counts; finding change requests across workspaces and
 * filtering a workspace's list; and what each role does not get on these screens.
 */
import { json } from '../api';
import { assert, ok } from '../harness';
import type { Ui } from '../ui';
import { asPerson, editCell, openRequest, startDraft } from '../workflow';

const HARBOR_WAY_MODEL = 1;
const FUND_BUDGET = 5;
const FUND = 3;

interface Unread {
  unread: number;
}

/** The people the change request asks to review. */
async function reviewersOf(crId: number): Promise<string[]> {
  const cr = await json<{ reviewers: Array<{ userId: string }> }>(`/change-requests/${crId}`);
  return cr.reviewers.map((reviewer) => reviewer.userId);
}

async function unreadOf(user: string): Promise<number> {
  return (await json<Unread>('/me/notifications/unread-count', user)).unread;
}

/** The label of the bell in the top bar, once it shows `count`. */
async function bellSays(ui: Ui, count: number): Promise<void> {
  const label = count ? `Notifications, ${count} unread` : 'Notifications';
  await ui.page.waitForSelector(`[data-testid="notification-bell"][aria-label="${label}"]`);
}

/** Types into the field labelled `label`, then picks the person offered whose name has `name`. */
async function pickPerson(ui: Ui, selector: string, typed: string, name: string): Promise<void> {
  const field = await ui.page.waitForSelector(selector, { visible: true });
  await field?.click();
  await field?.type(typed);
  await ui.page.waitForFunction(
    (wanted) =>
      [...document.querySelectorAll('[role="option"]')].some((option) =>
        (option as HTMLElement).innerText.includes(wanted),
      ),
    {},
    name,
  );
  await ui.page.keyboard.press('Enter');
}

/** The rows of the change request list on the page: title, status and the line under it. */
async function requestRows(ui: Ui): Promise<Array<{ title: string; text: string }>> {
  return ui.page.$$eval('[data-testid="request-row"]', (rows) =>
    rows.map((row) => ({
      title: row.querySelector('a')?.innerText ?? '',
      text: (row as HTMLElement).innerText,
    })),
  );
}

/** Returns the change request it opens, still open, for the next step to comment on. */
async function defaultReviewers(ui: Ui): Promise<number> {
  await ui.switchUser('elena');
  await ui.go(`/f/${HARBOR_WAY_MODEL}`);
  await ui.visible('default-reviewers');
  await pickPerson(ui, 'input[aria-label="Add a reviewer"]', 'Pri', 'Priya Raman');
  await ui.page.waitForSelector('button[aria-label="Remove Priya Raman"]');
  const file = await json<{ defaultReviewers: string[] }>(`/files/${HARBOR_WAY_MODEL}`);
  assert(
    file.defaultReviewers.includes('priya'),
    'an owner finds Priya by name and makes her a default reviewer of the file',
  );
  await ui.shot('47-default-reviewers');
  const marcus = asPerson('marcus');
  const draftId = await startDraft(marcus, HARBOR_WAY_MODEL, 'Default reviewers');
  await editCell(marcus, draftId, 'Assumptions', 'B13', '6.3%');
  const crId = await openRequest(marcus, draftId, 'Asks its default reviewers', []);
  assert(
    (await reviewersOf(crId)).includes('priya'),
    'a change request opened on the file without naming reviewers asks Priya',
  );

  await ui.switchUser('marcus');
  await ui.go(`/f/${HARBOR_WAY_MODEL}`);
  await ui.waitText('Priya Raman');
  assert(
    (await ui.page.$('input[aria-label="Add a reviewer"]')) === null &&
      (await ui.page.$('button[aria-label="Remove Priya Raman"]')) === null,
    'an editor sees the default reviewers by name, with nothing to change',
  );
  return crId;
}

/** Marcus mentions Elena on his open change request `crId`. */
async function mentionAndNotify(ui: Ui, crId: number): Promise<void> {
  const before = await unreadOf('elena');
  await ui.switchUser('marcus');
  await ui.go(`/cr/${crId}`);
  await pickPerson(ui, '[data-testid="new-comment"]', 'Over to @Ele', 'Elena Vasquez');
  const written = await ui.page.$eval(
    '[data-testid="new-comment"]',
    (box) => (box as HTMLTextAreaElement).value,
  );
  assert(
    written === 'Over to @[Elena Vasquez](elena) ',
    'typing “@” and letters offers people; Enter writes the mention',
  );
  await ui.page.type('[data-testid="new-comment"]', 'for the vacancy assumption.');
  await ui.click('post-comment');
  await ui.page.waitForFunction(() =>
    [...document.querySelectorAll('.mention')].some(
      (mention) => (mention as HTMLElement).innerText === '@Elena Vasquez',
    ),
  );
  assert(
    !(await ui.page.content()).includes('@[Elena Vasquez](elena)'),
    'the comment shows “@Elena Vasquez”, never the raw form',
  );
  await ui.shot('48-mention-in-a-comment');

  const after = await unreadOf('elena');
  assert(after === before + 1, 'the mention reaches Elena as one new notification');
  await ui.switchUser('elena');
  await ui.go('/');
  await bellSays(ui, after);
  ok(`the top bar’s bell counts Elena’s unread notifications (${after})`);
  await ui.page.click('[data-testid="notification-bell"]');
  await ui.at('/notifications');
  await ui.clickText('[data-testid="notification"] a', 'Marcus Chen mentioned you');
  await ui.page.waitForFunction((id) => location.pathname === `/cr/${id}`, {}, crId);
  assert(
    (await unreadOf('elena')) === after - 1,
    'opening the notification goes to the change request and marks it read',
  );
  await bellSays(ui, after - 1);
  ok('and the bell counts one fewer');
}

async function findRequests(ui: Ui): Promise<void> {
  await ui.switchUser('marcus');
  await ui.page.click('a[aria-label="Find change requests"]');
  await ui.at('/search');
  // the field is drawn once the page has loaded
  const field = await ui.page.waitForSelector('input[type="search"]', { visible: true });
  // at full speed: the box keeps every letter, and the address follows it
  await field?.type('rent');
  // the list is everything until the words reach the address and the server's answer
  await ui.page.waitForFunction(() => {
    const rows = [...document.querySelectorAll('[data-testid="request-row"]')];
    return (
      new URLSearchParams(location.search).get('q') === 'rent' &&
      rows.length > 0 &&
      rows.every((row) => /rent/i.test(row.querySelector('a')?.textContent ?? '')) &&
      rows.some((row) => (row as HTMLElement).innerText.includes('Bayview'))
    );
  });
  const found = await requestRows(ui);
  assert(
    found.length > 1 &&
      found.every((row) => /rent/i.test(row.title)) &&
      found.some((row) => row.text.includes('120 Harbor Way')),
    `search: “rent” finds ${found.length} change requests in more than one workspace, each named`,
  );
  await ui.page.select('select[aria-label="Whose"]', 'author');
  // an empty list while the answer is on its way would pass "every row", so wait for rows
  await ui.page.waitForFunction(() => {
    const rows = [...document.querySelectorAll('[data-testid="request-row"]')];
    return (
      new URLSearchParams(location.search).get('whose') === 'author' &&
      rows.length > 0 &&
      rows.every((row) => (row as HTMLElement).innerText.includes('Marcus Chen'))
    );
  });
  const mine = await requestRows(ui);
  assert(mine.length >= 1, `“Opened by me” keeps only Marcus’s own (${mine.length})`);
  assert(
    new URL(ui.page.url()).search === '?q=rent&whose=author',
    'the search is kept in the address, to reload or share',
  );
  await ui.shot('49-search-across-workspaces');

  await ui.go(`/w/2?status=merged`);
  await ui.visible('request-row');
  const merged = await ui.page.$$eval('[data-testid="request-row"] .pill', (pills) =>
    pills.map((pill) => (pill as HTMLElement).innerText.trim()),
  );
  assert(
    merged.length > 0 && merged.every((status) => status.toLowerCase() === 'merged'),
    `a workspace’s list filtered to merged shows only merged change requests (${merged.length})`,
  );
}

async function roleLimits(ui: Ui): Promise<void> {
  await ui.switchUser('sarah');
  await ui.go(`/w/${FUND}`);
  await ui.click('tab-settings');
  await ui.waitText('Members');
  assert(
    (await ui.page.$('[data-testid="webhooks"]')) === null,
    'a reviewer’s workspace settings have no webhooks',
  );
  await ui.switchUser('david');
  await ui.go(`/f/${FUND_BUDGET}`);
  await ui.page.waitForSelector('main h1');
  assert(
    (await ui.page.$('input[aria-label="Add a reviewer"]')) === null,
    'a viewer cannot choose a file’s default reviewers',
  );
  await ui.go(`/cr/25`);
  await ui.page.waitForSelector('main h1');
  assert(
    (await ui.page.$('[data-testid="new-comment"]')) === null,
    'a viewer has no comment box to mention anyone in',
  );
  await ui.go('/notifications');
  await ui.waitText('Notifications');
  ok('a viewer still has their own notifications');
}

export async function collaboration(ui: Ui): Promise<void> {
  console.log('\nDefault reviewers, mentions and notifications, search, and each role’s limits');
  await ui.go('/');
  // a request of the run's own: the demo's may have been merged or closed by earlier flows
  await mentionAndNotify(ui, await defaultReviewers(ui));
  await findRequests(ui);
  await roleLimits(ui);
}
