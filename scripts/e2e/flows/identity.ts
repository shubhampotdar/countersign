/**
 * Accounts on a real installation, not the demo: a second server on an empty data folder, set up
 * by its first administrator, signed out and in (once with a wrong password), a session ended from
 * another browser while the page is open and signed in again over it, a new password from the
 * link an operator command prints, and a newcomer joining a workspace from an invitation link.
 */
import { spawnSync } from 'node:child_process';
import type { BrowserContext } from 'puppeteer-core';
import { assert, ok, serverEnv, startFreshServer, watched, type ServerSetup } from '../harness';
import { Ui } from '../ui';
import { accountsAndAdmin } from './accounts-and-admin';
import { integrations } from './integrations';

const ADMIN = { name: 'Ada Lovelace', email: 'ada@example.com' };
const PASSWORD = 'first password, long enough';
const NEW_PASSWORD = 'second password, also long';
const NEWCOMER = {
  name: 'Grace Hopper',
  email: 'grace@example.com',
  password: 'graces own password',
};
const WORKSPACE = 'Harbor Way closing';

/** A fresh browser profile (its own cookies) with one page on `base`. */
async function freshBrowser(ui: Ui, base: string): Promise<{ context: BrowserContext; as: Ui }> {
  const context = await ui.page.browser().createBrowserContext();
  return { context, as: new Ui(watched(await context.newPage()), base) };
}

async function signIn(as: Ui, password: string): Promise<void> {
  await as.type('sign-in-email', ADMIN.email);
  await as.type('sign-in-password', password);
  await as.click('sign-in-submit');
}

/** The one-time link `countersign user reset-password` prints for `email`. */
function resetLink(setup: ServerSetup, email: string): string {
  const run = spawnSync(
    'npm',
    ['run', '--silent', 'countersign', '--', 'user', 'reset-password', email],
    { env: serverEnv(setup), encoding: 'utf8' },
  );
  const link = run.stdout.split('\n').find((line) => line.startsWith('http'));
  if (run.status !== 0 || !link) throw new Error(`reset-password printed no link: ${run.stderr}`);
  return link.trim();
}

/**
 * POST `body` to `/api${path}` from `as`'s page, with its session cookie. Only a plain function
 * goes to the page: a named helper inside it would be wrapped by the build in a `__name` call that
 * exists only in Node.
 */
async function postFrom(as: Ui, path: string, body: object): Promise<unknown> {
  const answer = await as.page.evaluate(
    async (url, json) => {
      const response = await fetch(url, {
        method: 'POST',
        headers: { 'content-type': 'application/json' },
        body: json,
      });
      return { ok: response.ok, status: response.status, text: await response.text() };
    },
    `/api${path}`,
    JSON.stringify(body),
  );
  if (!answer.ok) throw new Error(`POST ${path}: ${answer.status} ${answer.text}`);
  return JSON.parse(answer.text) as unknown;
}

/**
 * A new workspace, and an invitation to it for the newcomer, made by whoever `as` is signed in as.
 * The server has no email set up, so it hands back the link to pass on.
 */
async function invitationLink(as: Ui): Promise<{ workspaceId: number; link: string | null }> {
  const workspace = (await postFrom(as, '/workspaces', { name: WORKSPACE })) as { id: number };
  const created = (await postFrom(as, `/workspaces/${workspace.id}/invitations`, {
    email: NEWCOMER.email,
    role: 'reviewer',
  })) as { link: string | null };
  return { workspaceId: workspace.id, link: created.link };
}

/** Whether the server lets the administrator in with `password`. */
async function acceptsPassword(base: string, password: string): Promise<boolean> {
  const response = await fetch(`${base}/api/auth/sign-in`, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ email: ADMIN.email, password }),
  });
  return response.ok;
}

export async function identity(ui: Ui): Promise<void> {
  console.log('\nAccounts on a real installation: setup, sign-in, a session ended, a reset link');
  const { base, setup } = await startFreshServer();
  const first = await freshBrowser(ui, base);
  const other = await freshBrowser(ui, base);
  const third = await freshBrowser(ui, base);
  const newcomer = await freshBrowser(ui, base);
  try {
    const { as } = first;
    await as.go('/');
    await as.at('/setup');
    await as.type('setup-name', ADMIN.name);
    await as.type('setup-email', ADMIN.email);
    await as.type('setup-password', PASSWORD);
    await as.shot('30-setup');
    await as.click('setup-submit');
    await as.at('/');
    await as.visible('first-run');
    ok(
      'a fresh installation sends everyone to setup, which makes the first administrator and signs them in',
    );
    await as.shot('30b-first-run');
    ok('with no workspaces yet, home is the first-run page that offers to make one');

    await as.click('person-menu');
    await as.click('sign-out');
    await as.at('/sign-in');
    ok('signing out lands on the sign-in page');

    await signIn(as, 'not the password at all');
    await as.visible('request-id');
    await as.shot('31-wrong-password');
    ok('a wrong password is refused with the server’s words and a reference');
    await signIn(as, PASSWORD);
    await as.at('/');
    ok('the right password signs in');

    // the same person in another browser signs the first browser's session out
    await other.as.go('/sign-in');
    await signIn(other.as, PASSWORD);
    await other.as.at('/');
    const ended = await other.as.page.evaluate(async () => {
      const sessions = (await (await fetch('/api/me/sessions')).json()) as {
        items: Array<{ id: number; current: boolean }>;
      };
      const elsewhere = sessions.items.find((session) => !session.current);
      if (!elsewhere) return false;
      return (await fetch(`/api/me/sessions/${elsewhere.id}`, { method: 'DELETE' })).ok;
    });
    assert(ended, 'another browser signs the first one out');
    // the first browser goes on working: its next request finds the session gone
    await as.page.evaluate(() => {
      history.pushState({}, '', '/w/1');
      dispatchEvent(new PopStateEvent('popstate'));
    });
    await as.visible('session-ended');
    await as.shot('32-session-ended');
    ok('the session ending mid-work opens sign-in over the page instead of leaving it');
    // a real browser lets a second Escape close a dialog whatever the page said to the first;
    // this dialog (like any dialog whose action is in flight) must stay
    await as.page.keyboard.press('Escape');
    await as.page.keyboard.press('Escape');
    await new Promise((settle) => setTimeout(settle, 300));
    const stillOpen = await as.page.$eval('dialog.modal', (dialog) => dialog.open);
    assert(
      stillOpen && new URL(as.page.url()).pathname === '/w/1',
      'Escape, pressed twice, neither closes that dialog nor leaves the page',
    );
    await as.type('session-password', PASSWORD);
    await as.click('session-sign-in');
    await as.page.waitForSelector('[data-testid="session-ended"]', { hidden: true });
    assert(
      new URL(as.page.url()).pathname === '/w/1',
      'signing in again over the page keeps the person where they were',
    );

    const link = resetLink(setup, ADMIN.email);
    assert(
      link.startsWith(`${base}/reset-password#`),
      'the operator command prints a reset link with the token after #',
    );
    await third.as.page.goto(link, { waitUntil: 'networkidle0' });
    await third.as.type('new-password', NEW_PASSWORD);
    await third.as.shot('33-new-password');
    await third.as.click('new-password-save');
    await third.as.at('/');
    ok('the reset link sets a new password and signs in');
    assert(
      (await acceptsPassword(base, NEW_PASSWORD)) && !(await acceptsPassword(base, PASSWORD)),
      'the new password works and the old one no longer does',
    );

    const { workspaceId, link: invite } = await invitationLink(third.as);
    assert(
      invite?.startsWith(`${base}/invite#`) === true,
      'an invitation made without email gives a link with the token after #',
    );
    await newcomer.as.page.goto(invite, { waitUntil: 'networkidle0' });
    await newcomer.as.waitText(`Join ${WORKSPACE}`);
    assert(
      !new URL(newcomer.as.page.url()).hash,
      'the invitation page takes the token out of the address',
    );
    await newcomer.as.type('accept-name', NEWCOMER.name);
    await newcomer.as.type('accept-password', NEWCOMER.password);
    await newcomer.as.shot('34-invitation');
    await newcomer.as.click('accept');
    await newcomer.as.at(`/w/${workspaceId}`);
    await newcomer.as.waitText(WORKSPACE);
    ok('a newcomer makes an account from the link and lands in the workspace, signed in');

    await accountsAndAdmin({
      base,
      admin: third.as,
      adminEmail: ADMIN.email,
      adminPassword: NEW_PASSWORD,
      grace: newcomer.as,
      workspaceId,
      fresh: async () => freshBrowser(ui, base),
    });
    await integrations({ base, admin: third.as, grace: newcomer.as, workspaceId });
  } finally {
    await Promise.all(
      [first, other, third, newcomer].map(async (browser) => browser.context.close()),
    );
  }
}
