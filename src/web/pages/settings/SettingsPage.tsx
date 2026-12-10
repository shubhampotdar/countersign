/**
 * Your settings: profile, password, notifications, sessions and API tokens, one section per address
 * (`/settings/password`). The demo's sample people have no accounts, so it has none of these.
 */
import type { ReactElement } from 'react';
import { NavLink, useParams } from 'react-router-dom';
import { useCrumbs } from '../../crumbs';
import { useIdentity } from '../../identity/IdentityProvider';
import { NotificationsSection } from './NotificationsSection';
import { PasswordSection } from './PasswordSection';
import { ProfileSection } from './ProfileSection';
import { SessionsSection } from './SessionsSection';
import { TokensSection } from './TokensSection';

const SECTIONS = {
  profile: 'Profile',
  password: 'Password',
  notifications: 'Notifications',
  sessions: 'Sessions',
  tokens: 'API tokens',
} as const;
type Section = keyof typeof SECTIONS;

function sectionOf(param: string | undefined): Section | null {
  if (param === undefined) return 'profile';
  return Object.keys(SECTIONS).find((key): key is Section => key === param) ?? null;
}

export function SettingsPage(): ReactElement {
  const { state } = useIdentity();
  const section = sectionOf(useParams().section);
  useCrumbs([
    { label: 'Your settings', to: '/settings' },
    ...(section && section !== 'profile' ? [{ label: SECTIONS[section] }] : []),
  ]);
  if (state.status !== 'signed-in') {
    return (
      <div className="page">
        <h1>Your settings</h1>
        <p className="mt muted">
          This is the demo: its sample people have no settings, passwords or API tokens.
        </p>
      </div>
    );
  }
  const { me } = state;
  return (
    <div className="page" style={{ maxWidth: 900 }}>
      <div className="ph">
        <div className="grow">
          <h1>Your settings</h1>
          <div className="sub">{me.email}</div>
        </div>
      </div>
      <div className="settings-layout">
        <nav className="settings-nav" aria-label="Settings sections">
          {Object.entries(SECTIONS).map(([key, label]) => (
            <NavLink key={key} to={key === 'profile' ? '/settings' : `/settings/${key}`} end>
              {label}
            </NavLink>
          ))}
        </nav>
        <section className="card grow" aria-label={section ? SECTIONS[section] : 'Not found'}>
          {section === 'profile' ? <ProfileSection me={me} /> : null}
          {section === 'password' ? <PasswordSection /> : null}
          {section === 'notifications' ? <NotificationsSection /> : null}
          {section === 'sessions' ? <SessionsSection /> : null}
          {section === 'tokens' ? <TokensSection /> : null}
          {section === null ? <div className="card-b">There is no such section.</div> : null}
        </section>
      </div>
    </div>
  );
}
