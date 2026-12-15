/** The top bar: the app's name, the breadcrumb trail of the current page, and who is acting. */
import { lazy, Suspense, type ReactElement } from 'react';
import { Link } from 'react-router-dom';
import { ChevronRight, Search } from 'lucide-react';
import { APP_NAME } from '../../shared/glossary';
import { useCrumbTrail } from '../crumbs';
import { useIdentity } from '../identity/IdentityProvider';
import { NotificationBell } from './NotificationBell';
import { PersonMenu } from './PersonMenu';

// loaded only when the server runs the demo (D9)
const DemoCorner = lazy(() =>
  import('../demo/DemoCorner').then((m) => ({ default: m.DemoCorner })),
);

export function BrandMark(): ReactElement {
  return (
    <span className="brand-mark" aria-hidden>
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

function Breadcrumbs(): ReactElement {
  const crumbs = useCrumbTrail();
  return (
    <nav className="crumbs" aria-label="Breadcrumb">
      {crumbs.map((c) => (
        <span key={`${c.to ?? ''}:${c.label}`} className="row crumb">
          <ChevronRight size={14} className="sep" />
          {c.to ? (
            <Link to={c.to}>{c.label}</Link>
          ) : (
            <span className="ellipsis current" aria-current="page">
              {c.label}
            </span>
          )}
        </span>
      ))}
    </nav>
  );
}

/** The way to finding change requests across your workspaces. */
function FindLink(): ReactElement {
  return (
    <Link
      to="/search"
      className="bell"
      aria-label="Find change requests"
      title="Find change requests"
    >
      <Search size={18} aria-hidden />
    </Link>
  );
}

function WhoIsActing(): ReactElement | null {
  const { state } = useIdentity();
  if (state.status === 'signed-in') {
    return (
      <>
        <FindLink />
        <NotificationBell />
        <PersonMenu me={state.me} />
      </>
    );
  }
  if (state.status !== 'demo') return null;
  return (
    <>
      <FindLink />
      <NotificationBell />
      <Suspense fallback={null}>
        <DemoCorner />
      </Suspense>
    </>
  );
}

export function TopBar(): ReactElement {
  return (
    <header className="topbar">
      <Link to="/" className="brand">
        <BrandMark />
        <span className="brand-name">{APP_NAME}</span>
      </Link>
      <Breadcrumbs />
      <div className="spacer" />
      <WhoIsActing />
    </header>
  );
}
