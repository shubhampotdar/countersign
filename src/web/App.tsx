/**
 * The app: who is using it decides which pages exist (identity), then the session, toasts and
 * breadcrumbs every page shares, the top bar, and the pages.
 */
import { Suspense, useEffect, useRef, type ReactElement, type ReactNode } from 'react';
import { useLocation } from 'react-router-dom';
import type { User } from '../shared/api/records';
import { AppRoutes } from './AppRoutes';
import { ErrorBoundary } from './components/ErrorBoundary';
import { ErrorState, PageState } from './components/states';
import { CrumbsProvider } from './crumbs';
import { SignedInRoutes, SetupRoutes, SignedOutRoutes } from './IdentityRoutes';
import { focusHeadingWhenDrawn } from './identity/focus-heading';
import { AnotherPerson } from './identity/AnotherPerson';
import { type IdentityState, IdentityProvider, useIdentity } from './identity/IdentityProvider';
// in the main bundle, not loaded on demand: it exists to save the work on the page, so it must
// already be here when the session ends (a deploy may have replaced the files on the server)
import { SessionEndedDialog } from './identity/SessionEndedDialog';
import { SessionProvider } from './session';
import { ShortcutsProvider } from './shell/Shortcuts';
import { TopBar } from './shell/TopBar';
import { ToastProvider } from './toast';

function Shell({ children }: { children: ReactNode }): ReactElement {
  const { pathname } = useLocation();
  const first = useRef(true);
  useEffect(() => {
    window.scrollTo(0, 0);
    if (first.current) {
      first.current = false;
      return;
    }
    // a move that took away the control focus was on (a save leaving the editor) leaves focus
    // nowhere: the new page's heading takes it, so the keyboard does not start from the top
    return focusHeadingWhenDrawn({ onlyIfLost: true });
    // oxlint-disable-next-line react/exhaustive-effect-dependencies -- a new page starts at the top: the effect runs on navigation, which pathname stands for
  }, [pathname]);
  return (
    <ShortcutsProvider>
      <CrumbsProvider>
        <TopBar />
        <main>
          <ErrorBoundary resetKey={pathname}>
            <Suspense fallback={<PageState error={null} />}>{children}</Suspense>
          </ErrorBoundary>
        </main>
      </CrumbsProvider>
    </ShortcutsProvider>
  );
}

function SignedInApp({
  userId,
  account,
  demo,
  over,
}: {
  userId: string;
  account: User | null;
  demo: boolean;
  /**
   * shown over the page, which stays as it was behind it (typing, scroll): the session ended
   * mid-work, or someone else is signed in now
   */
  over?: ReactElement | null;
}): ReactElement {
  return (
    // keyed by person: when someone else signs in, nothing the previous person loaded survives
    // (requests in flight are aborted as their pages unmount)
    <SessionProvider key={userId} userId={userId} account={account}>
      <SignedInRoutes
        demo={demo}
        app={
          <Shell>
            <AppRoutes />
          </Shell>
        }
      />
      {over}
    </SessionProvider>
  );
}

/** If the dialog itself fails, the page under it stays, and this says what to do. */
function SessionEndedFallback(): ReactElement {
  return (
    <div className="banner bad session-ended-fallback" role="alert">
      Your session has ended. Copy anything you typed, then reload the page to sign in again.
    </div>
  );
}

/** If the notice itself fails, the page under it stays, and this says what to do. */
function AnotherPersonFallback(): ReactElement {
  return (
    <div className="banner bad session-ended-fallback" role="alert">
      Someone else is signed in in this browser now. Copy anything you typed, then reload the page.
    </div>
  );
}

/** Who is using the app, once that is known; null while the app asks the server. */
function whoKey(state: IdentityState): string | null {
  if (state.status === 'signed-in') return `signed-in:${state.me.id}`;
  if (state.status === 'demo') return `demo:${state.actingAs}`;
  return state.status === 'loading' ? null : state.status;
}

/** After the first page, a change of person moves the focus to the new page's heading. */
function useFocusOnNewPerson(state: IdentityState): void {
  const who = whoKey(state);
  const before = useRef<string | null>(null);
  useEffect(() => {
    if (who === null) return;
    const was = before.current;
    before.current = who;
    if (was === null || was === who) return;
    return focusHeadingWhenDrawn();
  }, [who]);
}

function Gate(): ReactElement {
  const { state, retry } = useIdentity();
  useFocusOnNewPerson(state);
  switch (state.status) {
    case 'loading':
      return <PageState error={null} />;
    case 'failed':
      return (
        <div className="page">
          <ErrorState error={state.error} onRetry={retry} starting />
        </div>
      );
    case 'setup':
      return <SetupRoutes />;
    case 'signed-out':
      return <SignedOutRoutes />;
    case 'demo':
      return <SignedInApp userId={state.actingAs} account={null} demo />;
    case 'another-person': {
      // the page stays as it was, behind the notice: nothing more is sent from it (client.ts)
      const notice = (
        <ErrorBoundary resetKey="another-person" fallback={<AnotherPersonFallback />}>
          <AnotherPerson was={state.was} now={state.now} />
        </ErrorBoundary>
      );
      const { back } = state;
      return back.status === 'demo' ? (
        <SignedInApp userId={back.actingAs} account={null} demo over={notice} />
      ) : (
        <SignedInApp userId={back.me.id} account={back.me} demo={false} over={notice} />
      );
    }
    case 'signed-in':
      return (
        <SignedInApp
          userId={state.me.id}
          account={state.me}
          demo={false}
          over={
            state.sessionEnded ? (
              <ErrorBoundary resetKey="session-ended" fallback={<SessionEndedFallback />}>
                <SessionEndedDialog me={state.me} />
              </ErrorBoundary>
            ) : null
          }
        />
      );
  }
}

/** Toasts belong to the person they were said to: when someone else uses the app, they go. */
function PersonsToasts({ children }: { children: ReactNode }): ReactElement {
  const { state } = useIdentity();
  const person =
    state.status === 'signed-in'
      ? state.me.id
      : state.status === 'demo'
        ? state.actingAs
        : 'nobody';
  return <ToastProvider owner={person}>{children}</ToastProvider>;
}

export function App(): ReactElement {
  const { pathname } = useLocation();
  return (
    <IdentityProvider>
      <PersonsToasts>
        {/* whatever fails below, the app shows why instead of an empty page */}
        <ErrorBoundary resetKey={pathname}>
          <Suspense fallback={<PageState error={null} />}>
            <Gate />
          </Suspense>
        </ErrorBoundary>
      </PersonsToasts>
    </IdentityProvider>
  );
}
