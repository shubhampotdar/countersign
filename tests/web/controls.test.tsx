// @vitest-environment jsdom
/** Shared controls: tabs move with the arrow keys, dialogs submit and close, errors offer a retry. */
import { fireEvent, render, screen } from '@testing-library/react';
import { useState, type ReactElement } from 'react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it, vi } from 'vitest';
import { ApiError } from '../../src/web/api/client';
import { ConfirmDialog } from '../../src/web/components/ConfirmDialog';
import { Modal } from '../../src/web/components/Modal';
import { ErrorState } from '../../src/web/components/states';
import { TabButton, TabList } from '../../src/web/components/ui';
import { SessionProvider } from '../../src/web/session';
import { fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';

type Tab = 'files' | 'requests' | 'activity';

function Tabs(): ReactElement {
  const [tab, setTab] = useState<Tab>('files');
  return (
    <TabList label="Workspace views">
      <TabButton tab="files" current={tab} onSelect={setTab}>
        Files
      </TabButton>
      <TabButton tab="requests" current={tab} onSelect={setTab}>
        Requests
      </TabButton>
      <TabButton tab="activity" current={tab} onSelect={setTab}>
        Activity
      </TabButton>
    </TabList>
  );
}

const tab = (name: string): HTMLElement => screen.getByRole('tab', { name });

describe('TabList', () => {
  it('moves to and selects the next, previous, first and last tab from the keyboard', () => {
    render(<Tabs />);
    expect(screen.getByRole('tablist', { name: 'Workspace views' })).toBeTruthy();
    expect(tab('Files').tabIndex).toBe(0);
    expect(tab('Requests').tabIndex).toBe(-1);

    fireEvent.keyDown(tab('Files'), { key: 'ArrowRight' });
    expect(tab('Requests').getAttribute('aria-selected')).toBe('true');
    expect(document.activeElement).toBe(tab('Requests'));

    fireEvent.keyDown(tab('Requests'), { key: 'End' });
    expect(tab('Activity').getAttribute('aria-selected')).toBe('true');
    fireEvent.keyDown(tab('Activity'), { key: 'ArrowRight' });
    expect(tab('Files').getAttribute('aria-selected')).toBe('true');
    fireEvent.keyDown(tab('Files'), { key: 'ArrowLeft' });
    expect(tab('Activity').getAttribute('aria-selected')).toBe('true');
    fireEvent.keyDown(tab('Activity'), { key: 'Home' });
    expect(tab('Files').getAttribute('aria-selected')).toBe('true');
  });
});

/** A button that opens a dialog, to see where the focus goes when it closes. */
function Opener(): ReactElement {
  const [open, setOpen] = useState(false);
  return (
    <>
      <button type="button" onClick={() => setOpen(true)}>
        Open
      </button>
      {open ? (
        <Modal title="Lock a version" onClose={() => setOpen(false)}>
          <input aria-label="Name" data-autofocus />
        </Modal>
      ) : null}
    </>
  );
}

describe('Modal', () => {
  it('opens named by its title, focuses the marked field, and submits as a form', () => {
    const onSubmit = vi.fn();
    const onClose = vi.fn();
    render(
      <Modal
        title="Start a draft"
        onClose={onClose}
        onSubmit={onSubmit}
        footer={<button type="submit">Start draft</button>}
      >
        <input aria-label="Draft name" data-autofocus />
      </Modal>,
    );
    const dialog = screen.getByRole('dialog', { name: 'Start a draft' });
    expect(dialog.hasAttribute('open')).toBe(true);
    expect(document.activeElement).toBe(screen.getByLabelText('Draft name'));
    fireEvent.click(screen.getByRole('button', { name: 'Start draft' }));
    expect(onSubmit).toHaveBeenCalledTimes(1);
    expect(onClose).not.toHaveBeenCalled();
  });

  it('leaves closing to its owner on Escape and on the Close button', () => {
    const onClose = vi.fn();
    render(
      <Modal title="Add a file" onClose={onClose}>
        <p>Choose a file</p>
      </Modal>,
    );
    const dialog = screen.getByRole('dialog', { name: 'Add a file' });
    const cancel = new Event('cancel', { cancelable: true });
    fireEvent(dialog, cancel);
    expect(cancel.defaultPrevented).toBe(true);
    fireEvent.click(screen.getByRole('button', { name: 'Close' }));
    expect(onClose).toHaveBeenCalledTimes(2);
  });

  it('gives the focus back to where it was when it closes', () => {
    render(<Opener />);
    const opener = screen.getByRole('button', { name: 'Open' });
    opener.focus();
    fireEvent.click(opener);
    expect(document.activeElement).toBe(screen.getByLabelText('Name'));
    fireEvent.click(screen.getByRole('button', { name: 'Close' }));
    expect(document.activeElement).toBe(opener);
  });
});

/** Show an error as a page of someone signed in would, with a retry to count clicks on. */
const show = (error: ApiError, onRetry = vi.fn()): typeof onRetry => {
  fakeApi({ '/bootstrap': bootstrap });
  render(
    <MemoryRouter>
      <SessionProvider userId="ada" account={null}>
        <ErrorState error={error} onRetry={onRetry} />
      </SessionProvider>
    </MemoryRouter>,
  );
  return onRetry;
};
describe('ErrorState', () => {
  it('offers to try again when the server could not be reached', () => {
    const onRetry = show(new ApiError('The server could not be reached.', 'network', 0));
    expect(screen.getByRole('alert').textContent).toContain('could not be reached');
    fireEvent.click(screen.getByRole('button', { name: 'Try again' }));
    expect(onRetry).toHaveBeenCalledTimes(1);
  });

  it('does not offer a retry for a refusal, and links home for something missing', () => {
    show(new ApiError('No such change request.', 'refused', 404));
    expect(screen.queryByRole('button', { name: 'Try again' })).toBeNull();
    expect(screen.getByRole('link', { name: 'Go to your workspaces' }).getAttribute('href')).toBe(
      '/',
    );
  });
});

describe('ConfirmDialog', () => {
  it('starts on Cancel, so Enter never destroys anything by accident', () => {
    const onConfirm = vi.fn();
    const onCancel = vi.fn();
    render(
      <ConfirmDialog
        title="Discard this draft?"
        confirmLabel="Discard draft"
        onConfirm={onConfirm}
        onCancel={onCancel}
      >
        Its versions stay in the history.
      </ConfirmDialog>,
    );
    expect(screen.getByRole('dialog', { name: 'Discard this draft?' })).toBeTruthy();
    expect(document.activeElement).toBe(screen.getByRole('button', { name: 'Cancel' }));
    fireEvent.click(screen.getByRole('button', { name: 'Cancel' }));
    expect(onCancel).toHaveBeenCalledTimes(1);
    fireEvent.click(screen.getByRole('button', { name: 'Discard draft' }));
    expect(onConfirm).toHaveBeenCalledTimes(1);
  });
});
