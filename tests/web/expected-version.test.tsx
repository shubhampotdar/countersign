// @vitest-environment jsdom
/**
 * Every form that sends "the version I started from" keeps the version newest when the person's
 * input began. A page that loads again underneath (someone else saved meanwhile) does not move it,
 * so old input never goes out against the newer version without the person choosing that.
 */
import { fireEvent, render, screen, waitFor } from '@testing-library/react';
import type { ReactElement } from 'react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import { editDocumentDraft } from '../../src/shared/api/drafts';
import { call } from '../../src/web/api/call';
import { useAction } from '../../src/web/api/hooks';
import { ReviewModal } from '../../src/web/pages/change-request/ReviewModal';
import { UploadCard } from '../../src/web/pages/draft/UploadCard';
import { useDraftHead } from '../../src/web/pages/editor/DraftMoved';
import { KnownPeople } from '../../src/web/people';
import { SessionProvider } from '../../src/web/session';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import { CR_5, DRAFT_PAGE } from './fixtures/typed';

const STARTED_ON = 41;
const ARRIVED = 42;

function shell(element: ReactElement): ReactElement {
  return (
    <MemoryRouter>
      <ToastProvider>
        <SessionProvider userId="priya" account={null}>
          <KnownPeople users={bootstrap.users}>{element}</KnownPeople>
        </SessionProvider>
      </ToastProvider>
    </MemoryRouter>
  );
}

/** An editor's save, as the editors make it. */
function Editing({ head }: { head: number }): ReactElement {
  const draft = { ...DRAFT_PAGE, head: { ...DRAFT_PAGE.head, id: head } };
  const expected = useDraftHead(draft, draft.head.id);
  const { run } = useAction();
  const save = (): void =>
    void run(async () => {
      await call(editDocumentDraft, {
        params: { id: DRAFT_PAGE.draft.id },
        body: { blocks: [], message: 'm', headVersionId: expected.headVersionId },
      });
    }, expected.moved);
  return (
    <button type="button" onClick={save}>
      Save
    </button>
  );
}

interface Form {
  name: string;
  path: string;
  /** the form as the page draws it with `newest` the newest version on screen */
  draw: (newest: number) => ReactElement;
  /** the person's input: it begins on the version on screen */
  input: () => void;
  send: () => void;
  /** the version a sent request named */
  named: (call: FakeCall) => unknown;
}

const FORMS: Form[] = [
  {
    name: 'an upload',
    path: `/drafts/${DRAFT_PAGE.draft.id}/versions`,
    draw: (newest) => (
      <UploadCard
        draftId={DRAFT_PAGE.draft.id}
        headVersionId={newest}
        kind="xlsx"
        fileName="Model.xlsx"
        onDone={() => undefined}
      />
    ),
    input: () =>
      fireEvent.change(screen.getByTestId('upload-input'), {
        target: { files: [new File(['x'], 'Model.xlsx')] },
      }),
    send: () => fireEvent.click(screen.getByTestId('upload-submit')),
    named: (sent) => Number((sent.body as { headVersionId: string }).headVersionId),
  },
  {
    name: 'an editor’s save',
    path: `/drafts/${DRAFT_PAGE.draft.id}/doc-edits`,
    draw: (newest) => <Editing head={newest} />,
    input: () => undefined,
    send: () => fireEvent.click(screen.getByText('Save')),
    named: (sent) => (sent.body as { headVersionId: number }).headVersionId,
  },
  {
    name: 'a review',
    path: '/change-requests/5/reviews',
    draw: (newest) => (
      <ReviewModal
        crId={5}
        versionId={newest}
        initial="approved"
        onClose={() => undefined}
        onDone={() => undefined}
      />
    ),
    input: () => undefined,
    send: () => fireEvent.click(screen.getByTestId('submit-review')),
    named: (sent) => (sent.body as { versionId: number }).versionId,
  },
];

describe('the version a form is sent against', () => {
  it.each(FORMS)(
    '$name stays on the version its input began on when the page loads again',
    async (form) => {
      const api = fakeApi({ '/bootstrap': bootstrap, [form.path]: CR_5.head });
      const { rerender } = render(shell(form.draw(STARTED_ON)));
      form.input();
      // someone else saved: the page loads again with a newer version
      rerender(shell(form.draw(ARRIVED)));
      form.send();
      await waitFor(() => expect(api.calls.some((c) => c.path === form.path)).toBe(true));
      const sent = api.calls.find((c) => c.path === form.path);
      expect(sent && form.named(sent)).toBe(STARTED_ON);
    },
  );
});
