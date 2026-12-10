/**
 * A request whose files are over what can be merged at once. A read never fails because an act
 * would be refused: the request's page and its Changes tab load and compare as ever, the reason
 * is said where Merge would be, in the engine's words, and Merge is not offered. The merge page
 * says so too, with the way back; a merge sent anyway is refused as too large and changes nothing.
 * Run on a server of its own whose merge budget is smaller than any sample file.
 */
import { assert, ok, startSmallBudgetServer, watched } from '../harness';
import { Ui } from '../ui';
import { asSignedIn, type Caller } from '../workflow';

const SESSION_COOKIE_JAR = async (as: Ui): Promise<string> =>
  (await as.page.browserContext().cookies()).map((c) => `${c.name}=${c.value}`).join('; ');

/** Seeded requests run from 1 up; the demo has a few dozen. */
const SEEDED_REQUESTS = 40;

/**
 * An open workbook request whose Main has moved since its draft started. Main cannot move on this
 * server (every such merge is over its budget), so it is one the demo seeded; a request whose Main
 * has not moved merges as a copy, which no budget limits.
 */
async function openWithMainMoved(call: Caller): Promise<number> {
  for (let id = 1; id <= SEEDED_REQUESTS; id += 1) {
    const page = (await (await call(`/change-requests/${id}`)).json()) as {
      cr: { status: string };
      file: { kind: string };
      merge: { mainMoved: boolean };
    };
    if (page.cr.status === 'open' && page.file.kind === 'xlsx' && page.merge.mainMoved) return id;
  }
  throw new Error('the demo seeds no open workbook request whose Main has moved');
}

export async function overBudget(ui: Ui): Promise<void> {
  console.log('\nA request too large to merge at once');
  const base = await startSmallBudgetServer();
  const context = await ui.page.browser().createBrowserContext();
  try {
    const as = new Ui(watched(await context.newPage()), base);
    await as.go('/');
    await as.switchUser('marcus');
    const marcus = await asSignedIn(as);
    const crId = await openWithMainMoved(marcus);

    const read = (await (await marcus(`/change-requests/${crId}`)).json()) as {
      mergeRefusal: { kind: string; message: string } | null;
    };
    assert(
      read.mergeRefusal?.kind === 'too_large',
      `the request's page read answers, saying the merge is too large (request ${crId}: ${read.mergeRefusal?.kind ?? 'none'})`,
    );
    await as.go(`/cr/${crId}`);
    const said = await as.textOf('[data-testid="merge-refusal"]');
    assert(
      /too large|limit/i.test(said) &&
        (await as.page.$('[data-testid="merge-button"]')) === null &&
        (await as.page.$('[data-testid="resolve-conflicts"]')) === null,
      `the request's page loads, says why it cannot be merged (“${said.trim()}”), and offers no merge`,
    );
    await as.shot('70-over-merge-budget');

    await as.go(`/cr/${crId}/changes`);
    await as.page.waitForSelector('[data-testid="diff-grid"], [data-testid="changes-refused"]');
    assert(
      (await as.page.$('[data-testid="changes-refused"]')) === null,
      'its Changes tab still compares the draft with its starting point',
    );

    await as.go(`/cr/${crId}/merge`);
    const onMerge = await as.textOf('[data-testid="merge-too-large"]');
    assert(
      onMerge.includes(said.trim().slice(-40)) || /too large|limit/i.test(onMerge),
      'the merge page says the same, with the way back, and no merge',
    );

    const cr = (await (await marcus(`/change-requests/${crId}`)).json()) as {
      main: { id: number };
      head: { id: number };
    };
    // sent as the browser would, past the page that does not offer it
    const refused = await fetch(`${base}/api/change-requests/${crId}/merge`, {
      method: 'POST',
      headers: { 'content-type': 'application/json', cookie: await SESSION_COOKIE_JAR(as) },
      body: JSON.stringify({
        resolutions: {},
        mainVersionId: cr.main.id,
        draftVersionId: cr.head.id,
      }),
    });
    assert(
      refused.status === 413,
      `a merge sent anyway is refused as too large (${refused.status})`,
    );
    ok('over the merge budget, the request reads as ever and is never offered as mergeable');
  } finally {
    await context.close();
  }
}
