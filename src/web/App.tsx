/**
 * The app shell: top bar (brand, breadcrumbs, who you are acting as) and the
 * routes. Every page reads its own data; the shell only provides the session,
 * toasts and the breadcrumb trail.
 */
import { useEffect, useRef, useState, type ReactElement, type ReactNode } from 'react';
import { Link, Route, Routes, useLocation } from 'react-router-dom';
import { Check, ChevronDown, ChevronRight } from 'lucide-react';
import { APP_NAME } from '../shared/glossary';
import { Avatar } from './components/ui';
import { CrumbsProvider, useCrumbTrail } from './crumbs';
import { SessionProvider, useSession } from './session';
import { ToastProvider } from './toast';
import { HomePage } from './pages/Home';
import { WorkspacePage } from './pages/Workspace';
import { FilePage } from './pages/File';
import { DraftPage } from './pages/Draft';
import { ChangeRequestPage } from './pages/change-request/ChangeRequestPage';
import { MergePage } from './pages/Merge';
import { EditorPage } from './pages/Editor';
import { VersionPage } from './pages/Version';
import { EvidencePage } from './pages/Evidence';
import { ComparePage } from './pages/Compare';
import { SincePage } from './pages/Since';

function UserSwitcher(): ReactElement {
  const { boot, me, userId, switchUser } = useSession();
  const [open, setOpen] = useState(false);
  const ref = useRef<HTMLDivElement>(null);
  useEffect(() => {
    const closeOnOutsideClick = (e: MouseEvent): void => {
      if (ref.current && e.target instanceof Node && !ref.current.contains(e.target)) {
        setOpen(false);
      }
    };
    document.addEventListener('mousedown', closeOnOutsideClick);
    return () => document.removeEventListener('mousedown', closeOnOutsideClick);
  }, []);
  return (
    <div className="user-switch" ref={ref}>
      <button
        type="button"
        className="user-btn"
        onClick={() => setOpen((wasOpen) => !wasOpen)}
        data-testid="user-switcher"
      >
        <Avatar user={me} />
        <span className="who">
          <span>{me?.name ?? '…'}</span>
          <small>{me ? `${me.title} · ${me.team}` : ''}</small>
        </span>
        <ChevronDown size={15} />
      </button>
      {open ? (
        <div className="menu">
          <div className="menu-h">Act as (demo — no real sign-in)</div>
          {boot?.users.map((u) => (
            <button
              type="button"
              key={u.id}
              className={`menu-item ${u.id === userId ? 'active' : ''}`}
              onClick={() => {
                switchUser(u.id);
                setOpen(false);
              }}
              data-testid={`as-${u.id}`}
            >
              <Avatar user={u} />
              <span className="grow">
                <div className="bold">{u.name}</div>
                <div className="small muted">
                  {u.title} · {u.team}
                </div>
              </span>
              {u.id === userId ? <Check size={16} /> : null}
            </button>
          ))}
        </div>
      ) : null}
    </div>
  );
}

function Breadcrumbs(): ReactElement {
  const crumbs = useCrumbTrail();
  return (
    <nav className="crumbs">
      {crumbs.map((c) => (
        <span key={`${c.to ?? ''}:${c.label}`} className="row" style={{ gap: 6 }}>
          <ChevronRight size={14} className="sep" />
          {c.to ? (
            <Link to={c.to}>{c.label}</Link>
          ) : (
            <span className="ellipsis" style={{ color: '#fff' }}>
              {c.label}
            </span>
          )}
        </span>
      ))}
    </nav>
  );
}

function BrandMark(): ReactElement {
  return (
    <span className="brand-mark">
      <svg width="16" height="16" viewBox="0 0 32 32">
        <path
          d="M7 17l6 6 12-14"
          stroke="white"
          strokeWidth="3.6"
          fill="none"
          strokeLinecap="round"
          strokeLinejoin="round"
        />
      </svg>
    </span>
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
      <header className="topbar">
        <Link to="/" className="brand" style={{ textDecoration: 'none' }}>
          <BrandMark />
          {APP_NAME}
        </Link>
        <Breadcrumbs />
        <div className="spacer" />
        <UserSwitcher />
      </header>
      {/* re-mount pages when the acting user changes so permissions refresh */}
      <div key={userId}>{children}</div>
    </CrumbsProvider>
  );
}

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
