/**
 * Your settings, a workspace's members and invitations, and administration, on a real
 * installation (the identity flow's server) rather than the demo: what each screen sends reaches
 * the server, and what the server then allows or refuses shows on the next page.
 */
import type { BrowserContext } from 'puppeteer-core';
import { assert, ok } from '../harness';
import { Downloads } from '../downloads';
import type { Ui } from '../ui';

export interface Accounts {
  base: string;
  /** the administrator, Ada, signed in; she owns `workspaceId` */
  admin: Ui;
  adminEmail: string;
  adminPassword: string;
  /** Grace, signed in; a reviewer in `workspaceId` */
  grace: Ui;
  workspaceId: number;
  /** a new browser profile (its own cookies) on the same server, closed by the caller */
  fresh: () => Promise<{ context: BrowserContext; as: Ui }>;
}

const THIRD_PASSWORD = 'third password, longer still';
const TOKEN_NAME = 'Nightly export';
const INVITED = 'someone@example.com';
const GRACES_WORKSPACE = 'Grace’s side project';

const byName = (role: string, name: string): string =>
  `::-p-aria([name="${name}"][role="${role}"])`;

async function press(as: Ui, name: string): Promise<void> {
  const button = await as.page.waitForSelector(byName('button', name), { visible: true });
  // the element itself, as a toast from an earlier step may lie over where it is drawn
  await button?.evaluate((element) => (element as HTMLElement).click());
}

async function valueOf(as: Ui, textbox: string): Promise<string> {
  const input = await as.page.waitForSelector(byName('textbox', textbox), { visible: true });
  return (await input?.evaluate((element) => (element as HTMLInputElement).value)) ?? '';
}

/** Choose a role, and confirm it in the dialog that names the person and both roles. */
async function changeRole(as: Ui, select: string, value: string): Promise<void> {
  const element = await as.page.waitForSelector(byName('combobox', select), { visible: true });
  await element?.select(value);
  await press(as, 'Change role');
}

/** The status `/api/me` answers to a request carrying `token`. */
async function statusWithToken(base: string, token: string): Promise<number> {
  const response = await fetch(`${base}/api/me`, { headers: { authorization: `Bearer ${token}` } });
  return response.status;
}

async function signedInWith(base: string, email: string, password: string): Promise<boolean> {
  const response = await fetch(`${base}/api/auth/sign-in`, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ email, password }),
  });
  return response.ok;
}

async function yourSettings(accounts: Accounts, contexts: BrowserContext[]): Promise<void> {
  const { admin, base } = accounts;
  await admin.click('person-menu');
  await admin.visible('administration');
  await (await admin.page.waitForSelector(byName('link', 'Your settings')))?.click();
  await admin.at('/settings');
  await admin.type('profile-title', 'Analyst of engines');
  await press(admin, 'Save profile');
  await admin.waitText('Profile saved');
  await admin.go('/settings');
  assert(
    (await admin.page.$eval(
      '[data-testid="profile-title"]',
      (i) => (i as HTMLInputElement).value,
    )) === 'Analyst of engines',
    'a saved profile is there after a reload',
  );

  await admin.go('/settings/password');
  await admin.type('change-current-password', 'not my password');
  await admin.type('change-new-password', THIRD_PASSWORD);
  await press(admin, 'Change password');
  await admin.page.waitForSelector('[data-testid="change-current-password"][aria-invalid="true"]');
  ok('a wrong current password is marked on its own field');
  await admin.type('change-current-password', accounts.adminPassword);
  await press(admin, 'Change password');
  await admin.waitText('Password changed');
  assert(
    (await signedInWith(base, accounts.adminEmail, THIRD_PASSWORD)) &&
      !(await signedInWith(base, accounts.adminEmail, accounts.adminPassword)),
    'the password changed in settings is the one the server now accepts',
  );

  // a second browser, then "sign out everywhere else" from the first
  const second = await accounts.fresh();
  contexts.push(second.context);
  await second.as.go('/sign-in');
  await second.as.type('sign-in-email', accounts.adminEmail);
  await second.as.type('sign-in-password', THIRD_PASSWORD);
  await second.as.click('sign-in-submit');
  await second.as.at('/');
  await admin.go('/settings/sessions');
  await admin.waitText('This browser');
  await press(admin, 'Sign out everywhere else');
  await admin.waitText('Signed out of');
  // its next request, for a page that loads data, finds the session gone
  await second.as.page.evaluate((to) => {
    history.pushState({}, '', to);
    dispatchEvent(new PopStateEvent('popstate'));
  }, `/w/${accounts.workspaceId}`);
  await second.as.visible('session-ended');
  ok('signing out everywhere else from settings ends the other browser’s session');

  await admin.go('/settings/tokens');
  await admin.type('token-name', TOKEN_NAME);
  await press(admin, 'Make token');
  const token = await valueOf(admin, 'New API token');
  assert((await statusWithToken(base, token)) === 200, 'the API token made in settings works');
  await admin.shot('35-api-token');
  await press(admin, `Revoke ${TOKEN_NAME}`);
  await press(admin, 'Revoke');
  await admin.waitText(`${TOKEN_NAME} revoked`);
  assert((await statusWithToken(base, token)) === 401, 'a revoked token is refused at once');
}

async function membersAndInvitations(
  accounts: Accounts,
  contexts: BrowserContext[],
): Promise<void> {
  const { admin, grace, workspaceId } = accounts;
  const workspace = `/w/${workspaceId}`;

  await grace.go(workspace);
  const reviewerNote = await grace.textOf('[data-testid="role-note"]');
  assert(
    /reviewer/.test(reviewerNote) && (await grace.page.$('[data-testid="add-file"]')) === null,
    `a reviewer cannot add a file and is told why: “${reviewerNote}”`,
  );

  await admin.go(workspace);
  await admin.click('tab-settings');
  await changeRole(admin, 'Role of Grace Hopper', 'editor');
  await admin.waitText('Grace Hopper is now editor');
  await grace.go(workspace);
  await grace.visible('add-file');
  ok('made an editor, Grace gets “Add a file”');
  await changeRole(admin, 'Role of Grace Hopper', 'viewer');
  await admin.waitText('Grace Hopper is now viewer');
  await grace.go(workspace);
  await grace.visible('role-note');
  assert(
    (await grace.page.$('[data-testid="add-file"]')) === null,
    'made a viewer, Grace’s “Add a file” is gone',
  );
  await grace.shot('36-viewer-on-a-real-server');

  await changeRole(admin, 'Role of Ada Lovelace', 'editor');
  await admin.waitText('is the only owner of this workspace');
  await press(admin, 'Cancel');
  ok('the last owner cannot step down, and the server says why');

  await admin.type('invite-email', INVITED);
  await press(admin, 'Invite');
  const link = await valueOf(admin, 'Invitation link');
  await press(admin, `Withdraw the invitation to ${INVITED}`);
  await admin.waitText('withdrawn');
  const stranger = await accounts.fresh();
  contexts.push(stranger.context);
  await stranger.as.page.goto(link, { waitUntil: 'networkidle0' });
  await stranger.as.waitText('This invitation no longer works');
  ok('a withdrawn invitation’s link no longer works');
}

async function administration(accounts: Accounts): Promise<void> {
  const { admin, grace } = accounts;

  await grace.go('/');
  await grace.click('new-workspace');
  await grace.type('new-workspace-name', GRACES_WORKSPACE);
  await press(grace, 'Create workspace');
  await grace.page.waitForFunction(() => /^\/w\/\d+$/.test(location.pathname));
  const gracesId = Number(new URL(grace.page.url()).pathname.split('/')[2]);
  ok('anyone signed in can create a workspace while the instance allows it');

  // every account with its controls: on a phone, "Reset link" and "End access" go under the name
  await admin.go('/admin');
  await admin.page.waitForSelector('[data-testid="users"] .list-item');
  await admin.measure('every account listed');

  await admin.go('/admin/workspaces');
  await press(admin, `Become an owner of ${GRACES_WORKSPACE}`);
  await press(admin, 'Become an owner');
  await admin.waitText(`You are now an owner of ${GRACES_WORKSPACE}`);
  await admin.go(`/w/${gracesId}`);
  await admin.visible('add-file');
  ok('an administrator takes ownership of a workspace they were not in');

  await admin.go('/admin/settings');
  const adminsOnly = await admin.page.waitForSelector(byName('radio', 'Administrators only'));
  await adminsOnly?.click();
  await press(admin, 'Save settings');
  await admin.waitText('Settings saved');
  await grace.go('/');
  const refused = await grace.page.$eval('[data-testid="new-workspace"]', (button) => ({
    disabled: (button as HTMLButtonElement).disabled,
    reason:
      document.getElementById(button.getAttribute('aria-describedby') ?? '')?.textContent ?? '',
  }));
  assert(
    refused.disabled && refused.reason === 'Only administrators can create workspaces here.',
    'with creation limited to administrators, a member’s button is disabled with the reason',
  );
  await admin.go('/');
  assert(
    !(await admin.page.$eval(
      '[data-testid="new-workspace"]',
      (b) => (b as HTMLButtonElement).disabled,
    )),
    'an administrator can still create one',
  );

  await admin.go('/admin/audit');
  for (const action of [
    'Password changed',
    'API token revoked',
    'Member role changed',
    'Invitation withdrawn',
    'Workspace claimed by an administrator',
    'Instance settings changed',
  ]) {
    await admin.waitText(action);
  }
  ok('the audit log lists what was done above');
  await admin.shot('37-audit-log', true);
  const downloads = await Downloads.catchOn(admin.page);
  const before = downloads.names();
  await admin.click('audit-export');
  const exported = await downloads.next(before);
  assert(
    exported.name.endsWith('.csv') && exported.bytes.toString('utf8').includes('workspace-claimed'),
    'the audit log downloads as CSV with the same events',
  );
}

export async function accountsAndAdmin(accounts: Accounts): Promise<void> {
  console.log('\nYour settings, members and invitations, administration: on a real installation');
  const contexts: BrowserContext[] = [];
  try {
    await yourSettings(accounts, contexts);
    await membersAndInvitations(accounts, contexts);
    await administration(accounts);
  } finally {
    await Promise.all(contexts.map(async (context) => context.close()));
  }
}
