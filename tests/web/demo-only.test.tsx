// @vitest-environment jsdom
/**
 * The demo's helper for trying an upload (a sample edited copy to download) exists only on a
 * server running the demo; on a real instance its address answers 404, so it is not offered there.
 */
import { render, screen } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { InstanceInfo } from '../../src/shared/api/instance';
import { InstanceContext } from '../../src/web/identity/IdentityProvider';
import { UploadCard } from '../../src/web/pages/draft/UploadCard';
import { SessionProvider } from '../../src/web/session';
import { ToastProvider } from '../../src/web/toast';
import { DEMO_INSTANCE, INSTANCE } from './instances';

function card(instance: InstanceInfo): void {
  render(
    <MemoryRouter>
      <ToastProvider>
        <InstanceContext.Provider value={instance}>
          <SessionProvider userId="priya" account={null}>
            <UploadCard
              draftId={3}
              headVersionId={41}
              kind="xlsx"
              fileName="Model.xlsx"
              onDone={() => undefined}
            />
          </SessionProvider>
        </InstanceContext.Provider>
      </ToastProvider>
    </MemoryRouter>,
  );
}

describe('the sample edited copy', () => {
  it('is offered in the demo', () => {
    card(DEMO_INSTANCE);
    expect(screen.getByText(/download a sample edited copy/)).toBeTruthy();
  });

  it('is not offered on a real instance', () => {
    card(INSTANCE);
    expect(screen.queryByText(/sample edited copy/)).toBeNull();
  });
});
