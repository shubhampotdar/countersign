/**
 * The app's pages for someone signed in (or acting as a sample person in the demo). Each page is
 * loaded the first time it is visited, so the first screen downloads only its own code.
 */
import { lazy, type ReactElement } from 'react';
import { Link, Route, Routes } from 'react-router-dom';
import { INVITATION_PATH } from '../shared/api/links';
import { useCrumbs } from './crumbs';

const HomePage = lazy(() => import('./pages/Home').then((m) => ({ default: m.HomePage })));
const NotificationsPage = lazy(() =>
  import('./pages/notifications/NotificationsPage').then((m) => ({ default: m.NotificationsPage })),
);
const SearchPage = lazy(() =>
  import('./pages/search/SearchPage').then((m) => ({ default: m.SearchPage })),
);
const AboutPage = lazy(() => import('./pages/AboutPage').then((m) => ({ default: m.AboutPage })));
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
const InvitationPage = lazy(() =>
  import('./pages/identity/InvitationPage').then((m) => ({ default: m.InvitationPage })),
);
const SettingsPage = lazy(() =>
  import('./pages/settings/SettingsPage').then((m) => ({ default: m.SettingsPage })),
);
const AdminPage = lazy(() =>
  import('./pages/admin/AdminPage').then((m) => ({ default: m.AdminPage })),
);
const VersionPage = lazy(() => import('./pages/Version').then((m) => ({ default: m.VersionPage })));

function NotFound(): ReactElement {
  useCrumbs([{ label: 'Page not found' }]);
  return (
    <div className="page">
      <h1>Page not found</h1>
      <p className="mt">
        <Link to="/">Go home</Link>
      </p>
    </div>
  );
}

export function AppRoutes(): ReactElement {
  return (
    <Routes>
      <Route path="/" element={<HomePage />} />
      <Route path="/w/:id" element={<WorkspacePage />} />
      <Route path="/compare" element={<ComparePage />} />
      <Route path="/about" element={<AboutPage />} />
      <Route path="/notifications" element={<NotificationsPage />} />
      <Route path="/search" element={<SearchPage />} />
      <Route path="/f/:id" element={<FilePage />} />
      <Route path="/f/:id/since/:vid" element={<SincePage />} />
      <Route path="/d/:id" element={<DraftPage />} />
      <Route path="/d/:id/edit" element={<EditorPage />} />
      <Route path="/cr/:id" element={<ChangeRequestPage tab="conversation" />} />
      <Route path="/cr/:id/changes" element={<ChangeRequestPage tab="changes" />} />
      <Route path="/cr/:id/merge" element={<MergePage />} />
      <Route path="/cr/:id/evidence" element={<EvidencePage />} />
      <Route path="/v/:id" element={<VersionPage />} />
      <Route path={INVITATION_PATH} element={<InvitationPage />} />
      <Route path="/settings" element={<SettingsPage />} />
      <Route path="/settings/:section" element={<SettingsPage />} />
      <Route path="/admin" element={<AdminPage />} />
      <Route path="/admin/:section" element={<AdminPage />} />
      <Route path="*" element={<NotFound />} />
    </Routes>
  );
}
