/** The signed-in person's menu: who they are signed in as, their settings, administration, About, signing out. */
import type { ReactElement } from 'react';
import { Info, Keyboard, LogOut, Settings, ShieldCheck } from 'lucide-react';
import { Link, useNavigate } from 'react-router-dom';
import type { Me } from '../../shared/api/identity';
import { useIdentity } from '../identity/IdentityProvider';
import { PersonButton } from './PersonButton';
import { useShowShortcuts } from './Shortcuts';
import { useMenu } from './useMenu';

export function PersonMenu({ me }: { me: Me }): ReactElement {
  const { signOut } = useIdentity();
  const showShortcuts = useShowShortcuts();
  const navigate = useNavigate();
  const { open, toggle, close, ref, buttonRef, menuId } = useMenu();
  return (
    <div className="user-switch" ref={ref}>
      <PersonButton
        ref={buttonRef}
        person={me}
        open={open}
        onToggle={toggle}
        menuId={menuId}
        testId="person-menu"
      />
      {open ? (
        <div className="menu" id={menuId}>
          <div className="menu-h">
            Signed in as <span className="bold">{me.email ?? me.name}</span>
          </div>
          <Link to="/settings" className="menu-item" onClick={close}>
            <Settings size={16} />
            <span className="grow">Your settings</span>
          </Link>
          {me.role === 'admin' ? (
            <Link to="/admin" className="menu-item" onClick={close} data-testid="administration">
              <ShieldCheck size={16} />
              <span className="grow">Administration</span>
            </Link>
          ) : null}
          <Link to="/about" className="menu-item" onClick={close}>
            <Info size={16} />
            <span className="grow">About this server</span>
          </Link>
          <button
            type="button"
            className="menu-item"
            onClick={() => {
              close();
              showShortcuts();
            }}
          >
            <Keyboard size={16} />
            <span className="grow">Keyboard shortcuts</span>
          </button>
          <button
            type="button"
            className="menu-item"
            onClick={() => {
              close();
              void signOut().then(() => navigate('/sign-in'));
            }}
            data-testid="sign-out"
          >
            <LogOut size={16} />
            <span className="grow">Sign out</span>
          </button>
        </div>
      ) : null}
    </div>
  );
}
