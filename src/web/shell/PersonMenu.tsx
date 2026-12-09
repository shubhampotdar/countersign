/** The signed-in person's menu: who they are signed in as, and signing out. */
import type { ReactElement } from 'react';
import { LogOut } from 'lucide-react';
import { useNavigate } from 'react-router-dom';
import type { Me } from '../../shared/api/identity';
import { useIdentity } from '../identity/IdentityProvider';
import { PersonButton } from './PersonButton';
import { useMenu } from './useMenu';

export function PersonMenu({ me }: { me: Me }): ReactElement {
  const { signOut } = useIdentity();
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
