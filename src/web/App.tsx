/**
 * The app: the session, toasts and breadcrumbs every page shares, the top bar, and the routes.
 * Each page is loaded the first time it is visited, so the first screen downloads only its own code.
 */
import { lazy, Suspense, useEffect, type ReactElement, type ReactNode } from 'react';
import { Link, Route, Routes, useLocation } from 'react-router-dom';
import { ErrorBoundary } from './components/ErrorBoundary';
import { PageState } from './components/states';
import { CrumbsProvider } from './crumbs';
import { SessionProvider, useSession } from './session';
import { TopBar } from './shell/TopBar';
import { ToastProvider } from './toast';

const HomePage = lazy(() => import('./pages/Home').then((m) => ({ default: m.HomePage })));
const ComparePage = lazy(() =>
  import('./pages/compare/ComparePage').then((m) => ({ default: m.ComparePage })),
);
const WorkspacePage = lazy(() =>
  import('./pages/workspace/WorkspacePage').then((m) => ({ default: m.WorkspacePage })),
);
const FilePage = lazy(() => import('./pages/file/FilePage').then((m) => ({ default: m.FilePage })));
const SincePage = lazy(() => import('./pages/Since').then((m) => ({ default: m.SincePage })));
const DraftPage = lazy(() =>
  import('./pages/draft/DraftPage').then((m) => ({ default: m.DraftPage })),
);
const EditorPage = lazy(() =>
  import('./pages/editor/EditorPage').then((m) => ({ default: m.EditorPage })),
);
const ChangeRequestPage = lazy(() =>
  import('./pages/change-request/ChangeRequestPage').then((m) => ({
    default: m.ChangeRequestPage,
  })),
);
const MergePage = lazy(() =>
  import('./pages/merge/MergePage').then((m) => ({ default: m.MergePage })),
);
const EvidencePage = lazy(() =>
  import('./pages/evidence/EvidencePage').then((m) => ({ default: m.EvidencePage })),
);
const VersionPage = lazy(() => import('./pages/Version').then((m) => ({ default: m.VersionPage })));

function NotFound(): ReactElement {
  return (
    <div className="page">
      <h1>Page not found</h1>
      <p className="mt">
        <Link to="/">Go home</Link>
      </p>
    </div>
  );
}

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
        {/* re-mount pages when the acting user changes so permissions refresh */}
        <ErrorBoundary resetKey={pathname} key={userId}>
          <Suspense fallback={<PageState error={null} />}>{children}</Suspense>
        </ErrorBoundary>
      </main>
    </CrumbsProvider>
  );
}

export function App(): ReactElement {
  return (
    <SessionProvider>
      <ToastProvider>
        <Shell>
          <Routes>
            <Route path="/" element={<HomePage />} />
            <Route path="/w/:id" element={<WorkspacePage />} />
            <Route path="/compare" element={<ComparePage />} />
            <Route path="/f/:id" element={<FilePage />} />
            <Route path="/f/:id/since/:vid" element={<SincePage />} />
            <Route path="/d/:id" element={<DraftPage />} />
            <Route path="/d/:id/edit" element={<EditorPage />} />
            <Route path="/cr/:id" element={<ChangeRequestPage tab="conversation" />} />
            <Route path="/cr/:id/changes" element={<ChangeRequestPage tab="changes" />} />
            <Route path="/cr/:id/merge" element={<MergePage />} />
            <Route path="/cr/:id/evidence" element={<EvidencePage />} />
            <Route path="/v/:id" element={<VersionPage />} />
            <Route path="*" element={<NotFound />} />
          </Routes>
        </Shell>
      </ToastProvider>
    </SessionProvider>
  );
}
