import { createContext, useContext, useEffect, useRef, useState, type ReactNode } from 'react';
import { Link, Route, Routes, useLocation } from 'react-router-dom';
import { Check, ChevronDown, ChevronRight } from 'lucide-react';
import { APP_NAME } from '../shared/glossary';
import { Avatar, SessionProvider, ToastProvider, useSession } from './components/ui';
import { HomePage } from './pages/Home';
import { WorkspacePage } from './pages/Workspace';
import { FilePage } from './pages/File';
import { DraftPage } from './pages/Draft';
import { ChangeRequestPage } from './pages/ChangeRequest';
import { MergePage } from './pages/Merge';
import { EditorPage } from './pages/Editor';
import { VersionPage } from './pages/Version';
import { EvidencePage } from './pages/Evidence';
import { ComparePage } from './pages/Compare';
import { SincePage } from './pages/Since';

export interface Crumb { label: string; to?: string }
const CrumbCtx = createContext<(c: Crumb[]) => void>(() => undefined);
export function useCrumbs(crumbs: Crumb[] | null) {
  const set = useContext(CrumbCtx);
  const key = JSON.stringify(crumbs);
  useEffect(() => { if (crumbs) set(crumbs); /* eslint-disable-next-line react-hooks/exhaustive-deps */ }, [key]);
}

function UserSwitcher() {
  const { boot, me, userId, switchUser } = useSession();
  const [open, setOpen] = useState(false);
  const ref = useRef<HTMLDivElement>(null);
  useEffect(() => {
    const h = (e: MouseEvent) => { if (ref.current && !ref.current.contains(e.target as Node)) setOpen(false); };
    document.addEventListener('mousedown', h);
    return () => document.removeEventListener('mousedown', h);
  }, []);
  return (
    <div className="user-switch" ref={ref}>
      <button className="user-btn" onClick={() => setOpen((o) => !o)} data-testid="user-switcher">
        <Avatar user={me} />
        <span className="who"><span>{me?.name ?? '…'}</span><small>{me ? `${me.title} · ${me.team}` : ''}</small></span>
        <ChevronDown size={15} />
      </button>
      {open && (
        <div className="menu">
          <div className="menu-h">Act as (demo — no real sign-in)</div>
          {boot?.users.map((u) => (
            <button key={u.id} className={`menu-item ${u.id === userId ? 'active' : ''}`} onClick={() => { switchUser(u.id); setOpen(false); }} data-testid={`as-${u.id}`}>
              <Avatar user={u} />
              <span className="grow"><div className="bold">{u.name}</div><div className="small muted">{u.title} · {u.team}</div></span>
              {u.id === userId && <Check size={16} />}
            </button>
          ))}
        </div>
      )}
    </div>
  );
}

function Shell({ children }: { children: ReactNode }) {
  const [crumbs, setCrumbs] = useState<Crumb[]>([]);
  const loc = useLocation();
  useEffect(() => { window.scrollTo(0, 0); }, [loc.pathname]);
  const { userId } = useSession();
  return (
    <CrumbCtx.Provider value={setCrumbs}>
      <header className="topbar">
        <Link to="/" className="brand" style={{ textDecoration: 'none' }}>
          <span className="brand-mark">
            <svg width="16" height="16" viewBox="0 0 32 32"><path d="M7 17l6 6 12-14" stroke="white" strokeWidth="3.6" fill="none" strokeLinecap="round" strokeLinejoin="round" /></svg>
          </span>
          {APP_NAME}
        </Link>
        <nav className="crumbs">
          {crumbs.map((c, i) => (
            <span key={i} className="row" style={{ gap: 6 }}>
              <ChevronRight size={14} className="sep" />
              {c.to ? <Link to={c.to}>{c.label}</Link> : <span className="ellipsis" style={{ color: '#fff' }}>{c.label}</span>}
            </span>
          ))}
        </nav>
        <div className="spacer" />
        <UserSwitcher />
      </header>
      {/* re-mount pages when the acting user changes so permissions refresh */}
      <div key={userId}>{children}</div>
    </CrumbCtx.Provider>
  );
}

export function App() {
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
            <Route path="*" element={<div className="page"><h1>Page not found</h1><p className="mt"><Link to="/">Go home</Link></p></div>} />
          </Routes>
        </Shell>
      </ToastProvider>
    </SessionProvider>
  );
}
