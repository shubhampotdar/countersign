/**
 * Instance administration, for people whose instance role is `admin`: people, the audit log,
 * every workspace, and the instance's settings, one section per address (`/admin/audit`). Anyone
 * else is told the page is not theirs before anything is asked of the server.
 */
import type { ReactElement } from 'react';
import { NavLink, useParams } from 'react-router-dom';
import { useCrumbs } from '../../crumbs';
import { useIdentity } from '../../identity/IdentityProvider';
import { AuditSection } from './AuditSection';
import { InstanceSettingsSection } from './InstanceSettingsSection';
import { UsersSection } from './UsersSection';
import { WorkspacesSection } from './WorkspacesSection';

const SECTIONS = {
  users: 'People',
  audit: 'Audit log',
  workspaces: 'Workspaces',
  settings: 'Settings',
} as const;
type Section = keyof typeof SECTIONS;

function sectionOf(param: string | undefined): Section | null {
  if (param === undefined) return 'users';
  return Object.keys(SECTIONS).find((key): key is Section => key === param) ?? null;
}

function NotYours({ text }: { text: string }): ReactElement {
  return (
    <div className="page">
      <h1>Administration</h1>
      <p className="mt muted">{text}</p>
    </div>
  );
}

export function AdminPage(): ReactElement {
  const { state } = useIdentity();
  const section = sectionOf(useParams().section);
  useCrumbs([
    { label: 'Administration', to: '/admin' },
    ...(section && section !== 'users' ? [{ label: SECTIONS[section] }] : []),
  ]);
  if (state.status === 'demo') return <NotYours text="The demo has no administration." />;
  if (state.status !== 'signed-in' || state.me.role !== 'admin') {
    return <NotYours text="This page is for the administrators of this instance." />;
  }
  return (
    <div className="page" style={{ maxWidth: 1100 }}>
      <div className="ph">
        <div className="grow">
          <h1>Administration</h1>
          <div className="sub">
            {state.instance.name} {state.instance.version}
          </div>
        </div>
      </div>
      <div className="settings-layout">
        <nav className="settings-nav" aria-label="Administration sections">
          {Object.entries(SECTIONS).map(([key, label]) => (
            <NavLink key={key} to={key === 'users' ? '/admin' : `/admin/${key}`} end>
              {label}
            </NavLink>
          ))}
        </nav>
        <section
          className="card grow"
          style={{ minWidth: 0 }}
          aria-label={section ? SECTIONS[section] : 'Not found'}
        >
          {section === 'users' ? <UsersSection me={state.me} /> : null}
          {section === 'audit' ? <AuditSection /> : null}
          {section === 'workspaces' ? <WorkspacesSection /> : null}
          {section === 'settings' ? <InstanceSettingsSection /> : null}
          {section === null ? <div className="card-b">There is no such section.</div> : null}
        </section>
      </div>
    </div>
  );
}
