// @vitest-environment jsdom
/**
 * After an action that disables or removes the control that had focus, focus lands on a named
 * element the person can go on from, never on `<body>` (where a keyboard or screen reader user
 * would start again from the top of the page).
 */
import { fireEvent, render, screen, within } from '@testing-library/react';
import type { ReactElement } from 'react';
import { MemoryRouter } from 'react-router-dom';
import { describe, it } from 'vitest';
import type { CommentThread, ReviewerState } from '../../src/shared/api/change-requests';
import type { Webhook } from '../../src/shared/api/webhooks';
import type { WorkspaceAccess } from '../../src/shared/api/members';
import { App } from '../../src/web/App';
import { NewComment, ReplyBox } from '../../src/web/components/Comments';
import {
  CellDetails,
  type OutputMarker,
} from '../../src/web/components/version-preview/CellDetails';
import { MentionScope } from '../../src/web/components/mentions/MentionScope';
import { ReviewActions } from '../../src/web/pages/change-request/ReviewActions';
import { ReviewModal } from '../../src/web/pages/change-request/ReviewModal';
import { SettingsTab } from '../../src/web/pages/workspace/settings/SettingsTab';
import { KnownPeople } from '../../src/web/people';
import { SessionProvider } from '../../src/web/session';
import { ToastProvider } from '../../src/web/toast';
import { failing, fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import { WORKSPACE_1 } from './fixtures/typed';
import { INSTANCE } from './instances';
import { browserLikeFocus, expectFocusOn } from './focus';
import { freshTab } from './storage-modes';

browserLikeFocus();

const AT = '2026-12-10T08:00:00.000Z';
const OWNER: WorkspaceAccess = {
  role: 'owner',
  actions: ['read', 'comment', 'review', 'contribute', 'merge', 'manage', 'administer'],
  refusals: {},
};
const HOOK: Webhook = {
  id: 7,
  workspaceId: 1,
  url: 'https://ci.example.com/countersign',
  description: 'Build the closing binder',
  events: ['change_request.merged'],
  active: true,
  disabledAt: null,
  disabledReason: null,
  droppedCount: 0,
  droppedSince: null,
  revision: 1,
  createdBy: 'priya',
  createdAt: AT,
  lastDelivery: null,
};
const THREAD: CommentThread = {
  id: 40,
  crId: 5,
  authorId: 'priya',
  body: 'Is the rent right?',
  createdAt: AT,
  anchor: null,
  originalAnchor: null,
  outdated: false,
  resolved: false,
  resolvedBy: null,
  replies: [],
  repliesNextCursor: null,
};
const POSTED = { ...THREAD, id: 41, replies: [], mentions: [] };
const APPROVED: ReviewerState = {
  userId: 'priya',
  state: 'approved',
  at: AT,
  body: '',
  requiredByRule: false,
  versionNumber: 2,
  versionSha: 'abcdef0123456789',
  stale: false,
  dismissedReason: null,
  counts: true,
  notCountedReason: null,
};

function onPage(element: ReactElement): ReturnType<typeof render> {
  return render(onPageTree(element));
}

function onPageTree(element: ReactElement): ReactElement {
  return (
    <MemoryRouter>
      <ToastProvider>
        <SessionProvider userId="priya" account={null}>
          <KnownPeople users={bootstrap.users}>
            <MentionScope workspaceId={1}>{element}</MentionScope>
          </KnownPeople>
        </SessionProvider>
      </ToastProvider>
    </MemoryRouter>
  );
}

/** Focuses the control, as a keyboard user would, and presses it. */
function press(control: HTMLElement): void {
  control.focus();
  fireEvent.click(control);
}

function type(box: HTMLElement, text: string): void {
  fireEvent.change(box, { target: { value: text, selectionStart: text.length } });
}

describe('focus after an action', () => {
  it('posting a comment: back in the emptied comment box', async () => {
    fakeApi({ '/bootstrap': bootstrap, '/change-requests/5/comments': POSTED });
    onPage(<NewComment crId={5} anchor={null} onChanged={() => undefined} />);
    type(screen.getByTestId('new-comment'), 'Rent looks high');
    press(screen.getByTestId('post-comment'));
    await expectFocusOn('combobox', 'Comment');
  });

  it('a comment refused for coming too fast: back in the box with the text', async () => {
    fakeApi({
      '/bootstrap': bootstrap,
      '/change-requests/5/comments': () =>
        Response.json(
          { error: 'Too many comments.', code: 'rate_limited' },
          { status: 429, headers: { 'retry-after': '60' } },
        ),
    });
    onPage(<NewComment crId={5} anchor={null} onChanged={() => undefined} />);
    type(screen.getByTestId('new-comment'), 'Rent looks high');
    press(screen.getByTestId('post-comment'));
    await expectFocusOn('combobox', 'Comment');
    freshTab();
  });

  it('posting a reply: back in the emptied reply box', async () => {
    fakeApi({ '/bootstrap': bootstrap, '/change-requests/5/comments': POSTED });
    onPage(<ReplyBox thread={THREAD} onChanged={() => undefined} />);
    type(screen.getByRole('combobox', { name: 'Reply' }), 'Agreed');
    press(screen.getByRole('button', { name: /^Reply/ }));
    await expectFocusOn('combobox', 'Reply');
  });

  it.each([
    { from: HOOK, press: 'Pause', lands: 'Resume' },
    { from: { ...HOOK, active: false }, press: 'Resume', lands: 'Pause' },
    {
      // turned off by the server after failing deliveries
      from: {
        ...HOOK,
        active: false,
        disabledAt: AT,
        disabledReason: 'Turned off after 20 failures.',
      },
      press: 'Turn on again',
      lands: 'Pause',
    },
  ])('$press on a webhook: on the button, now “$lands”', async (step) => {
    let now = step.from;
    fakeApi({
      '/bootstrap': bootstrap,
      '/workspaces/1/members': { items: [], nextCursor: null },
      '/workspaces/1/invitations': { items: [], nextCursor: null, users: {} },
      '/workspaces/1/webhooks': () => ({ items: [now], users: {} }),
      '/webhooks/7': () => {
        now = { ...now, active: !now.active };
        return now;
      },
    });
    onPage(
      <SettingsTab workspace={WORKSPACE_1.workspace} access={OWNER} onSaved={() => undefined} />,
    );
    const row = await screen.findByTestId('webhook');
    press(within(row).getByRole('button', { name: step.press }));
    await expectFocusOn('button', step.lands);
  });

  it('a review refused because the request changed: on the way on the dialog offers', async () => {
    fakeApi({
      '/bootstrap': bootstrap,
      '/change-requests/5/reviews': failing(409, 'This change request is closed.', {
        code: 'conflict',
        reason: 'request_not_open',
      }),
    });
    onPage(
      <ReviewModal
        crId={5}
        versionId={41}
        initial="approved"
        onClose={() => undefined}
        onDone={() => undefined}
      />,
    );
    press(screen.getByTestId('submit-review'));
    await expectFocusOn('button', 'Load the page again');
  });

  it('approving: on the mark that replaces Approve', async () => {
    fakeApi({ '/bootstrap': bootstrap });
    const { rerender } = onPage(
      <ReviewActions myApproval={undefined} onReview={() => undefined} />,
    );
    screen.getByTestId('approve').focus();
    // the page loads again with the approval: Approve goes
    rerender(
      <MemoryRouter>
        <ToastProvider>
          <SessionProvider userId="priya" account={null}>
            <KnownPeople users={bootstrap.users}>
              <MentionScope workspaceId={1}>
                <ReviewActions myApproval={APPROVED} onReview={() => undefined} />
              </MentionScope>
            </KnownPeople>
          </SessionProvider>
        </ToastProvider>
      </MemoryRouter>,
    );
    await expectFocusOn('status', /You approved version 2/);
  });

  it('a sign-in refused: on the button, to try again', async () => {
    fakeApi({
      '/instance': INSTANCE,
      '/me': failing(401, 'Sign in to continue.'),
      '/auth/sign-in': failing(401, 'That email and password do not match.'),
    });
    render(
      <MemoryRouter initialEntries={['/sign-in']}>
        <App />
      </MemoryRouter>,
    );
    await screen.findByRole('heading', { name: 'Sign in' });
    fireEvent.change(screen.getByLabelText('Email'), { target: { value: 'ada@example.com' } });
    fireEvent.change(screen.getByLabelText('Password'), { target: { value: 'wrong password' } });
    press(screen.getByRole('button', { name: 'Sign in' }));
    await screen.findByText('That email and password do not match.', { exact: false });
    await expectFocusOn('button', 'Sign in');
  });

  describe('making a cell a key output', () => {
    const SHEET = {
      name: 'Inputs',
      rowCount: 2,
      colCount: 2,
      cells: { '1:1': { r: 1, c: 1, value: 5, text: '5' } },
    };
    const details = (save: () => Promise<boolean>, outputs: OutputMarker[] = []): ReactElement => (
      <CellDetails
        sheet={SHEET}
        at={{ r: 1, c: 1, side: 'new' }}
        fileId={1}
        blame={false}
        onMakeOutput={save}
        outputs={outputs}
      />
    );

    it('refused: back in the label field, to correct it', async () => {
      fakeApi({});
      onPage(details(async () => false));
      press(screen.getByRole('button', { name: /Make this a key output/ }));
      press(screen.getByTestId('save-output'));
      await expectFocusOn('textbox', 'Label');
    });

    it('made: on the mark that replaces the form', async () => {
      fakeApi({});
      const { rerender } = onPage(details(async () => true));
      press(screen.getByRole('button', { name: /Make this a key output/ }));
      press(screen.getByTestId('save-output'));
      // the page loads again with the new key output
      rerender(
        onPageTree(
          details(async () => true, [{ label: 'Rent', reading: { sheet: 'Inputs', addr: 'A1' } }]),
        ),
      );
      await expectFocusOn('status', 'Key output: Rent');
    });
  });
});
