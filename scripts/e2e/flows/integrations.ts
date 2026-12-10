/**
 * Other systems, on a real installation (API tokens are off in the demo): a webhook made in the
 * workspace's settings, its secret shown once, its deliveries reaching a listener this flow
 * starts on this machine with a signature the secret checks, and one sent again; a check
 * reported from outside with an API token, which the workspace requires before merging. Then a
 * webhook whose receiver never answers: it is held back, more events come than may wait, so the
 * oldest are dropped and its row says so; turned off, it offers no test and no redelivery, and
 * what was waiting reads as not sent.
 */
import { createHmac } from 'node:crypto';
import { createServer, type Server } from 'node:http';
import type { AddressInfo } from 'node:net';
import { RENT_BOOK, rentWorkbook } from '../files';
import { assert, ok, sleep } from '../harness';
import type { ElementHandle } from 'puppeteer-core';
import type { Ui } from '../ui';
import {
  addFile,
  approve,
  asSignedIn,
  getJson,
  openRequest,
  sendJson,
  startDraft,
  upload,
  type Caller,
} from '../workflow';

const CHECK = 'Reconciliation';
const DETAILS = 'https://ci.example.com/runs/7';
const DELIVERY_WAIT_MS = 30_000;
const POLL_MS = 250;
/** the server's `MAX_PENDING_DELIVERIES` for one webhook, and a few events past it */
const MAX_WAITING = 100;
const MORE_THAN_MAY_WAIT = MAX_WAITING + 10;
const OFF_WORDS = 'This webhook is turned off, so nothing is sent to it. Turn it on first.';

interface Received {
  event: string;
  delivery: string;
  timestamp: string;
  signature: string;
  body: string;
}

/** A listener on a port the system picks, keeping every delivery it is sent. */
async function listen(): Promise<{ server: Server; url: string; received: Received[] }> {
  const received: Received[] = [];
  const server = createServer((request, response) => {
    let body = '';
    request.on('data', (chunk: Buffer) => (body += chunk.toString('utf8')));
    request.on('end', () => {
      received.push({
        event: String(request.headers['x-countersign-event'] ?? ''),
        delivery: String(request.headers['x-countersign-delivery'] ?? ''),
        timestamp: String(request.headers['x-countersign-timestamp'] ?? ''),
        signature: String(request.headers['x-countersign-signature'] ?? ''),
        body,
      });
      response.end('ok');
    });
  });
  await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve));
  const { port } = server.address() as AddressInfo;
  return { server, url: `http://127.0.0.1:${port}/countersign`, received };
}

/** A receiver that takes each delivery and never answers, so the server gives up on it. */
async function silent(): Promise<{ server: Server; url: string }> {
  const server = createServer(() => undefined);
  await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve));
  const { port } = server.address() as AddressInfo;
  return { server, url: `http://127.0.0.1:${port}/silent` };
}

/** The first delivery of `event` after the first `after` received, once it arrives. */
async function delivered(received: Received[], event: string, after = 0): Promise<Received> {
  const until = Date.now() + DELIVERY_WAIT_MS;
  while (Date.now() < until) {
    const found = received.slice(after).find((item) => item.event === event);
    if (found) return found;
    await sleep(POLL_MS);
  }
  throw new Error(`no ${event} delivery within ${DELIVERY_WAIT_MS / 1000}s`);
}

const signed = (secret: string, item: Received): boolean =>
  item.signature ===
  `sha256=${createHmac('sha256', secret).update(`${item.timestamp}.${item.body}`).digest('hex')}`;

/** The event a delivery carries, without its own delivery id and time of sending. */
function eventOf(item: Received): unknown {
  const { deliveryId: _id, at: _at, ...event } = JSON.parse(item.body) as Record<string, unknown>;
  return event;
}

/** A delivery sent again carries the same event, under a delivery id and time of its own. */
const sameEvent = (a: Received, b: Received): boolean =>
  JSON.stringify(eventOf(a)) === JSON.stringify(eventOf(b));

const byName = (role: string, name: string): string =>
  `::-p-aria([name="${name}"][role="${role}"])`;

async function press(as: Ui, role: string, name: string): Promise<void> {
  const element = await as.page.waitForSelector(byName(role, name), { visible: true });
  await element?.evaluate((target) => (target as HTMLElement).click());
}

async function fill(as: Ui, role: string, name: string, text: string): Promise<void> {
  const element = await as.page.waitForSelector(byName(role, name), { visible: true });
  await element?.click();
  await element?.type(text);
}

/** Reports `status` for the check on the change request, as another system holding `token`. */
async function report(base: string, token: string, crId: number, status: string): Promise<void> {
  const response = await fetch(`${base}/api/change-requests/${crId}/checks`, {
    method: 'POST',
    headers: { authorization: `Bearer ${token}`, 'content-type': 'application/json' },
    body: JSON.stringify({
      name: CHECK,
      status,
      summary: 'Totals against the ledger.',
      detailsUrl: DETAILS,
    }),
  });
  if (!response.ok)
    throw new Error(`report ${status}: ${response.status} ${await response.text()}`);
}

async function settingsOf(as: Ui, workspaceId: number): Promise<void> {
  await as.go(`/w/${workspaceId}`);
  await as.click('tab-settings');
  await as.waitText('Members');
}

async function makeWebhook(ada: Ui, workspaceId: number, url: string): Promise<string> {
  await settingsOf(ada, workspaceId);
  await ada.visible('webhooks');
  await fill(ada, 'textbox', 'Address to send to', url);
  await fill(ada, 'textbox', 'What it is for (optional)', 'Ledger robot');
  await press(ada, 'checkbox', 'A change request is opened');
  await press(ada, 'checkbox', 'A check finishes');
  await press(ada, 'button', 'Add webhook');
  const secretField = await ada.page.waitForSelector(byName('textbox', 'Webhook signing secret'), {
    visible: true,
  });
  const secret = (await secretField?.evaluate((input) => (input as HTMLInputElement).value)) ?? '';
  await ada.shot('50-webhook-secret-shown-once');
  await ada.page.reload({ waitUntil: 'networkidle0' });
  await ada.click('tab-settings');
  await ada.visible('webhook');
  assert(
    secret.length > 20 && (await ada.page.$('[data-testid="one-time-secret"]')) === null,
    'an owner adds a webhook in settings; its signing secret is shown once, then never again',
  );
  return secret;
}

async function requireCheck(ada: Ui): Promise<void> {
  const field = await ada.page.waitForSelector(byName('textbox', 'Checks that must pass'), {
    visible: true,
  });
  await field?.click();
  await field?.type(CHECK);
  await press(ada, 'button', 'Save rules');
  await ada.waitText('Rules saved');
}

/** Grace's change request to the rent workbook, asking `reviewer`. */
async function graceAsks(grace: Caller, workspaceId: number, reviewer: string): Promise<number> {
  const file = await addFile(
    grace,
    workspaceId,
    await rentWorkbook('Ledger tie-out.xlsx', RENT_BOOK),
  );
  const draftId = await startDraft(grace, file.id, 'Ledger tie-out');
  await upload(
    grace,
    draftId,
    await rentWorkbook('Ledger tie-out - draft.xlsx', {
      ...RENT_BOOK,
      note: 'Agreed to the ledger',
    }),
  );
  return openRequest(grace, draftId, 'Ledger tie-out', [reviewer]);
}

/** The settings row of the webhook sending to `url`, as drawn now. */
async function rowOf(as: Ui, url: string): Promise<ElementHandle<Element>> {
  await rowSays(as, url, url);
  for (const row of await as.page.$$('[data-testid="webhook"]'))
    if (await row.evaluate((element, wanted) => element.textContent?.includes(wanted), url))
      return row;
  throw new Error(`no webhook row for ${url}`);
}

/** Waits until the row of the webhook sending to `url` holds `words`. */
async function rowSays(as: Ui, url: string, words: string): Promise<void> {
  await as.page.waitForFunction(
    (wanted, said) =>
      [...document.querySelectorAll('[data-testid="webhook"]')].some(
        (row) => row.textContent?.includes(wanted) && row.textContent.includes(said),
      ),
    {},
    url,
    words,
  );
}

/** Comments on `crId` by each caller in turn, until `count` are posted or all are refused. */
async function comments(callers: Caller[], crId: number, count: number): Promise<number> {
  let posted = 0;
  for (const caller of callers) {
    while (posted < count) {
      try {
        await sendJson(caller, `/change-requests/${crId}/comments`, { body: `Tick ${posted + 1}` });
        posted++;
      } catch (error) {
        // the comment limit: the next person carries on
        if (String(error).includes(': 429 ')) break;
        throw error;
      }
    }
  }
  return posted;
}

async function heldBack(
  ada: Ui,
  callers: { asAda: Caller; asGrace: Caller },
  workspaceId: number,
  crId: number,
): Promise<void> {
  const { server, url } = await silent();
  try {
    const { webhook: made } = await sendJson<{ webhook: { id: number } }>(
      callers.asAda,
      `/workspaces/${workspaceId}/webhooks`,
      {
        url,
        description: 'Slow robot',
        events: ['comment.created'],
      },
    );
    // one delivery is under way to a receiver that does not answer, the rest wait behind it
    const posted = await comments([callers.asAda, callers.asGrace], crId, MORE_THAN_MAY_WAIT);
    assert(posted > MAX_WAITING, `more events than may wait were made (${posted})`);
    await settingsOf(ada, workspaceId);
    await rowSays(ada, url, `${MAX_WAITING} deliveries were already waiting`);
    const dropped = await (
      await rowOf(ada, url)
    ).$eval('[data-testid="webhook-dropped"]', (line) => line.textContent ?? '');
    assert(
      /\d+ events? (was|were) not sent, the first/.test(dropped),
      'with more events than may wait, the webhook says how many were not sent, since when, and why',
    );
    // the webhooks are below the rules: the shot is of the row that says it
    await (await rowOf(ada, url)).evaluate((row) => row.scrollIntoView({ block: 'center' }));
    await ada.shot('56-webhook-dropped-events');

    const pause = await (await rowOf(ada, url)).$('::-p-aria([name="Pause"][role="button"])');
    await pause?.click();
    await rowSays(ada, url, OFF_WORDS);
    const row = await rowOf(ada, url);
    const test = await row.$('::-p-aria([name="Send a test"][role="button"])');
    assert(
      await test?.evaluate((button) => (button as HTMLButtonElement).disabled),
      'turned off, the webhook says so and why, and offers no test delivery',
    );
    const deliveries = await row.$('::-p-aria([name="Deliveries"][role="button"])');
    await deliveries?.click();
    await rowSays(ada, url, 'Not sent: the webhook was turned off.');
    const again = await (
      await rowOf(ada, url)
    ).$$eval('[data-testid="delivery"] button', (buttons) =>
      buttons
        .filter((button) => button.textContent?.includes('Send again'))
        .map((button) => (button as HTMLButtonElement).disabled),
    );
    assert(
      again.length > 0 && again.every(Boolean),
      'what was waiting reads as not sent, and none of it can be sent again while the webhook is off',
    );
    await ada.shot('57-webhook-turned-off', true);

    // turned off in another tab while this one still shows it on: the test is refused
    // (`webhook_inactive`), and the row says why and is shown as it is now
    await (
      await rowOf(ada, url)
    ).$eval('::-p-aria([name="Resume"][role="button"])', (b) => (b as HTMLButtonElement).click());
    await rowSays(ada, url, 'Pause');
    const { items } = await getJson<{ items: { id: number; revision: number }[] }>(
      callers.asAda,
      `/workspaces/${workspaceId}/webhooks`,
    );
    const revision = items.find((w) => w.id === made.id)?.revision;
    await sendJson(callers.asAda, `/webhooks/${made.id}`, { active: false, revision }, 'PATCH');
    const stale = await (await rowOf(ada, url)).$('::-p-aria([name="Send a test"][role="button"])');
    await stale?.click();
    await rowSays(ada, url, OFF_WORDS);
    const after = await rowOf(ada, url);
    assert(
      await after.$eval(
        '::-p-aria([name="Send a test"][role="button"])',
        (b) => (b as HTMLButtonElement).disabled,
      ),
      'a test asked for on a webhook turned off in another tab is refused (webhook_inactive): the row says why, and offers no test',
    );
  } finally {
    server.closeAllConnections();
    server.close();
  }
}

export interface Integrations {
  base: string;
  /** Ada, signed in, owner of `workspaceId` */
  admin: Ui;
  /** Grace, signed in, an editor of `workspaceId` */
  grace: Ui;
  workspaceId: number;
}

export async function integrations({
  base,
  admin: ada,
  grace,
  workspaceId,
}: Integrations): Promise<void> {
  console.log('\nOther systems: a webhook to a listener here, a check reported with an API token');
  const { server, url, received } = await listen();
  try {
    const secret = await makeWebhook(ada, workspaceId, url);
    await requireCheck(ada);
    ok('the workspace names a check that must pass before merging');

    const asAda = await asSignedIn(ada);
    const asGrace = await asSignedIn(grace);
    const adaId = (await getJson<{ id: string }>(asAda, '/me')).id;
    // the accounts flow leaves Grace a viewer; she opens the change request here, as an editor
    const graceId = (await getJson<{ id: string }>(asGrace, '/me')).id;
    await sendJson(
      asAda,
      `/workspaces/${workspaceId}/members/${graceId}`,
      { role: 'editor' },
      'PATCH',
    );
    const crId = await graceAsks(asGrace, workspaceId, adaId);
    const opened = await delivered(received, 'change_request.opened');
    assert(
      signed(secret, opened) && JSON.parse(opened.body).data?.changeRequest?.id === crId,
      'opening a change request is delivered to the listener, signed with that secret',
    );

    await approve(asAda, crId);
    await ada.go(`/cr/${crId}`);
    await ada.visible('expected-checks');
    await ada.waitText(`Waiting for 1 required check`);
    const blocked = await ada.page.$eval(
      '[data-testid="merge-button"]',
      (button) => (button as HTMLButtonElement).disabled,
    );
    assert(blocked, 'approved, it still cannot merge: the required check has not been reported');

    const made = await sendJson<{ secret: string }>(asAda, '/me/tokens', {
      name: 'Ledger robot',
      scope: 'write',
      expiresAt: null,
    });
    await report(base, made.secret, crId, 'failed');
    await ada.page.reload({ waitUntil: 'networkidle0' });
    await ada.waitText('Reported by Ada Lovelace');
    const details = await ada.page.$eval(
      `[data-testid="checks-card"] a[href="${DETAILS}"]`,
      (link) => (link as HTMLAnchorElement).target,
    );
    assert(
      details === '_blank' &&
        (await ada.page.$eval(
          '[data-testid="merge-button"]',
          (button) => (button as HTMLButtonElement).disabled,
        )),
      'a check reported with an API token shows who reported it and a link to its details; failed, it blocks the merge',
    );
    await ada.shot('51-reported-check-blocks-merge', true);

    const before = received.length;
    await report(base, made.secret, crId, 'passed');
    await ada.page.reload({ waitUntil: 'networkidle0' });
    await ada.mergeEnabled();
    ok('reported as passed, the required check lets the change request merge');
    // the person's name is drawn apart from the words, so one activity item must hold both
    await ada.page.waitForFunction(
      (words) =>
        [...document.querySelectorAll('.tl-item')].some((item) => {
          const text = (item as HTMLElement).innerText;
          return text.includes('Ada Lovelace') && text.includes(words);
        }),
      {},
      `reported ${CHECK}: passed`,
    );
    ok('the activity says who reported the check and its result in words');
    const completed = await delivered(received, 'check.completed', before);
    assert(signed(secret, completed), 'the finished check is delivered to the listener, signed');

    const deliveries = await getJson<{ items: Array<{ id: number; event: string }> }>(
      asAda,
      `/webhooks/${(await getJson<{ items: Array<{ id: number }> }>(asAda, `/workspaces/${workspaceId}/webhooks`)).items[0].id}/deliveries`,
    );
    const first = deliveries.items.find((item) => item.event === 'change_request.opened');
    if (!first) throw new Error('the opened delivery is not listed');
    const resentFrom = received.length;
    await sendJson(asAda, `/webhook-deliveries/${first.id}/redeliver`, {});
    const resent = await delivered(received, 'change_request.opened', resentFrom);
    assert(
      sameEvent(resent, opened) && resent.delivery !== opened.delivery && signed(secret, resent),
      'a delivery sent again carries the same event, as a new delivery, signed',
    );
    await settingsOf(ada, workspaceId);
    await press(ada, 'button', 'Deliveries');
    await ada.waitText('sent again');
    await ada.shot('52-webhook-deliveries');
    ok('the webhook’s deliveries list each one, with the one sent again marked');

    await heldBack(ada, { asAda, asGrace }, workspaceId, crId);

    await settingsOf(grace, workspaceId);
    assert(
      (await grace.page.$('[data-testid="webhooks"]')) === null,
      'an editor’s workspace settings have no webhooks',
    );
  } finally {
    server.close();
  }
}
