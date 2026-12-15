/**
 * The demo's person menu (D9): one browser acts as each of the sample people in turn, to author,
 * review and approve, and a note in the top bar says the data is a demo.
 */
import type { ReactElement } from 'react';
import { Check } from 'lucide-react';
import { useAction } from '../api/hooks';
import { Avatar } from '../components/ui';
import { useIdentity } from '../identity/IdentityProvider';
import { useSession } from '../session';
import { PersonButton } from '../shell/PersonButton';
import { useMenu } from '../shell/useMenu';

function DemoNote(): ReactElement {
  return (
    <span className="demo-note" data-testid="demo-note">
      {/* on a phone the bar says only "Demo"; the rest stays for a screen reader */}
      Demo<span className="demo-more"> · sample data</span>
    </span>
  );
}

function ActAsMenu(): ReactElement {
  const { actAs } = useIdentity();
  const { run } = useAction();
  const { boot, me, userId } = useSession();
  const { open, toggle, close, ref, buttonRef, menuId } = useMenu();
  return (
    <div className="user-switch" ref={ref}>
      <PersonButton
        ref={buttonRef}
        person={me}
        open={open}
        onToggle={toggle}
        menuId={menuId}
        testId="user-switcher"
      />
      {open ? (
        <div className="menu" id={menuId}>
          <div className="menu-h">Act as (demo — no real sign-in)</div>
          {boot?.users.map((u) => (
            <button
              type="button"
              key={u.id}
              className={`menu-item ${u.id === userId ? 'active' : ''}`}
              aria-pressed={u.id === userId}
              onClick={() => {
                close();
                void run(() => actAs(u.id));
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

/** The right of the top bar in the demo. */
export function DemoCorner(): ReactElement {
  return (
    <>
      <DemoNote />
      <ActAsMenu />
    </>
  );
}
