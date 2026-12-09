/** The top bar: the app's name, the breadcrumb trail of the current page, and who is acting. */
import type { ReactElement } from 'react';
import { Link } from 'react-router-dom';
import { ChevronRight } from 'lucide-react';
import { APP_NAME } from '../../shared/glossary';
import { useCrumbTrail } from '../crumbs';
import { UserSwitcher } from './UserSwitcher';

function BrandMark(): ReactElement {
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

export function TopBar(): ReactElement {
  return (
    <header className="topbar">
      <Link to="/" className="brand">
        <BrandMark />
        {APP_NAME}
      </Link>
      <Breadcrumbs />
      <div className="spacer" />
      <UserSwitcher />
    </header>
  );
}
