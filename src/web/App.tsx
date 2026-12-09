/**
 * The app: who is using it decides which pages exist (identity), then the session, toasts and
 * breadcrumbs every page shares, the top bar, and the pages.
 */
import { lazy, Suspense, useEffect, type ReactElement, type ReactNode } from 'react';
import { useLocation } from 'react-router-dom';
import type { User } from '../shared/api/records';
import { AppRoutes } from './AppRoutes';
import { ErrorBoundary } from './components/ErrorBoundary';
import { PageState } from './components/states';
import { CrumbsProvider } from './crumbs';
import { SignedInRoutes, SetupRoutes, SignedOutRoutes } from './IdentityRoutes';
import { IdentityProvider, useIdentity } from './identity/IdentityProvider';
import { SessionProvider, useSession } from './session';
import { TopBar } from './shell/TopBar';
import { ToastProvider } from './toast';

// rarely needed, and it brings the form checks (zod) with it: loaded when a session ends
const SessionEndedDialog = lazy(() =>
  import('./identity/SessionEndedDialog').then((m) => ({ default: m.SessionEndedDialog })),
);

function Shell({ children }: { children: ReactNode }): ReactElement {
  const { pathname } = useLocation();
  useEffect(() => {
    window.scrollTo(0, 0);
    // oxlint-disable-next-line react/exhaustive-effect-dependencies -- a new page starts at the top: the effect runs on navigation, which pathname stands for
  }, [pathname]);
  const { userId } = useSession();
  return (
    <CrumbsProvider>
      <TopBar />
      <main>
        {/* re-mount pages when the person changes so permissions refresh */}
        <ErrorBoundary resetKey={pathname} key={userId}>
          <Suspense fallback={<PageState error={null} />}>{children}</Suspense>
        </ErrorBoundary>
      </main>
    </CrumbsProvider>
  );
}

function SignedInApp({
  userId,
  account,
  demo,
  ended,
}: {
  userId: string;
  account: User | null;
  demo: boolean;
  /** shown over the page when the session ended mid-work */
  ended?: ReactElement | null;
}): ReactElement {
  return (
    <SessionProvider userId={userId} account={account}>
      <SignedInRoutes
        demo={demo}
        app={
          <Shell>
            <AppRoutes />
          </Shell>
        }
      />
      {ended ? <Suspense fallback={null}>{ended}</Suspense> : null}
    </SessionProvider>
  );
}

function Gate(): ReactElement {
  const { state, retry } = useIdentity();
  switch (state.status) {
    case 'loading':
      return <PageState error={null} />;
    case 'failed':
      return <PageState error={state.error} onRetry={retry} />;
    case 'setup':
      return <SetupRoutes />;
    case 'signed-out':
      return <SignedOutRoutes />;
    case 'demo':
      return <SignedInApp userId={state.actingAs} account={null} demo />;
    case 'signed-in':
      return (
        <SignedInApp
          userId={state.me.id}
          account={state.me}
          demo={false}
          ended={state.sessionEnded ? <SessionEndedDialog me={state.me} /> : null}
        />
      );
  }
}

export function App(): ReactElement {
  return (
    <IdentityProvider>
      <ToastProvider>
        <Suspense fallback={<PageState error={null} />}>
          <Gate />
        </Suspense>
      </ToastProvider>
    </IdentityProvider>
  );
}
