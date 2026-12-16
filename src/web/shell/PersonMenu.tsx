/**
 * The signed-in person's menu: who they are signed in as, their settings, administration, About,
 * signing out. Signing out forgets what this browser keeps for them (so nobody else using it sees
 * it): when that is work not yet saved or sent, it asks first, saying what would be lost.
 */
import { useState, type ReactElement } from 'react';
import { Info, Keyboard, LogOut, Settings, ShieldCheck } from 'lucide-react';
import { Link, useNavigate } from 'react-router-dom';
import type { Me } from '../../shared/api/identity';
import { ConfirmDialog } from '../components/ConfirmDialog';
import { useIdentity } from '../identity/IdentityProvider';
import { keptWorkWords, noWork } from '../identity/kept-work-words';
import { keptWorkEverywhere } from '../kept-tabs';
import { PersonButton } from './PersonButton';
import { useShowShortcuts } from './Shortcuts';
import { useMenu } from './useMenu';

export function PersonMenu({ me }: { me: Me }): ReactElement {
  const { signOut } = useIdentity();
  const showShortcuts = useShowShortcuts();
  const navigate = useNavigate();
  const { open, toggle, close, ref, buttonRef, menuId } = useMenu();
  // what signing out would lose, while the person is asked whether to sign out anyway
  const [losing, setLosing] = useState<string | null>(null);
  const signOutNow = (): void => {
    void signOut().then(() => navigate('/sign-in'));
  };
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
              // the person's other tabs are asked too: what they hold goes with the sign-out
              void keptWorkEverywhere(me.id).then((work) => {
                if (noWork(work)) signOutNow();
                else setLosing(keptWorkWords(work));
              });
            }}
            data-testid="sign-out"
          >
            <LogOut size={16} />
            <span className="grow">Sign out</span>
          </button>
        </div>
      ) : null}
      {losing ? (
        <ConfirmDialog
          title="Sign out and lose unsaved work?"
          confirmLabel="Sign out and forget it"
          onConfirm={() => {
            setLosing(null);
            signOutNow();
          }}
          onCancel={() => setLosing(null)}
          testId="sign-out-anyway"
        >
          <p>This browser keeps your {losing}.</p>
          <p>
            Signing out forgets it here, so nobody else who uses this browser can see it. To keep
            it, stay signed in, and save, merge or send it first.
          </p>
        </ConfirmDialog>
      ) : null}
    </div>
  );
}
