/**
 * Email to one person (D18) is limited: a flood of comments or mentions is a
 * flood of notifications in the app, but not of email. Once the limit is
 * reached, one last email says so; email starts again an hour on.
 */
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { MAX_NOTIFICATION_EMAILS_PER_HOUR } from '../../src/server/notify/notifications';
import { mention } from '../../src/shared/api/common';
import { makeXlsx } from '../helpers';
import { openTestServices, type TestServices, PATIENT_TEST_MS } from './harness';

let services: TestServices;
let crId = 0;

beforeAll(async () => {
  services = openTestServices({ email: true });
  for (const [id, name] of [
    ['ana', 'Ana Owner'],
    ['bo', 'Bo Editor'],
  ])
    services.db.users.insertAccount({
      id,
      name,
      title: '',
      team: '',
      initials: name[0],
      color: '#000',
      email: `${id}@example.com`,
      role: 'member',
      passwordHash: null,
    });
  const { wf } = services;
  const workspaceId = wf.createWorkspace('Deals', '', {
    members: { ana: 'owner', bo: 'editor' },
  }).id;
  const file = await wf.addFile(workspaceId, 'M.xlsx', await makeXlsx({ S: [['A', 1]] }), 'ana');
  const draft = wf.startDraft(file.id, 'd', 'bo');
  await wf.addDraftVersion(draft.id, await makeXlsx({ S: [['A', 2]] }), 'v', 'bo', 'upload');
  crId = (await wf.openChangeRequest(draft.id, 'Change', '', [], 'bo')).id;
}, PATIENT_TEST_MS);

afterAll(() => services.close());

const mailTo = (address: string) =>
  services.db.emailOutbox.all().filter((e) => e.toAddress === address);

describe('email to one person', () => {
  it('stops at a limit an hour, with one email that says so, while the app has every notice', async () => {
    const before = mailTo('ana@example.com').length;
    const comments = MAX_NOTIFICATION_EMAILS_PER_HOUR + 20;
    for (let i = 0; i < comments; i++)
      await services.wf.addComment(
        crId,
        `${mention('Ana Owner', 'ana')} look ${i}`,
        null,
        null,
        'bo',
      );
    const mail = mailTo('ana@example.com').slice(before);
    expect(mail).toHaveLength(MAX_NOTIFICATION_EMAILS_PER_HOUR);
    expect(mail.at(-1)?.subject).toMatch(/more notifications/i);
    expect(services.db.notifications.countUnread('ana', 1000)).toBeGreaterThanOrEqual(comments);
  });
});
