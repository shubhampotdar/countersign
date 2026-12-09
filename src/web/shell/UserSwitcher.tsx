/**
 * The person menu at the right of the top bar. There is no sign-in yet, so it lets one browser act
 * as each of the sample people in turn: author, review and approve.
 */
import { useEffect, useId, useRef, useState, type ReactElement } from 'react';
import { Check, ChevronDown } from 'lucide-react';
import { Avatar } from '../components/ui';
import { useSession } from '../session';

export function UserSwitcher(): ReactElement {
  const { boot, me, userId, switchUser } = useSession();
  const [open, setOpen] = useState(false);
  const ref = useRef<HTMLDivElement>(null);
  const button = useRef<HTMLButtonElement>(null);
  const menuId = useId();
  useEffect(() => {
    if (!open) return;
    const closeOnOutsideClick = (e: MouseEvent): void => {
      if (ref.current && e.target instanceof Node && !ref.current.contains(e.target)) {
        setOpen(false);
      }
    };
    const closeOnEscape = (e: KeyboardEvent): void => {
      if (e.key !== 'Escape') return;
      setOpen(false);
      button.current?.focus();
    };
    document.addEventListener('mousedown', closeOnOutsideClick);
    document.addEventListener('keydown', closeOnEscape);
    return () => {
      document.removeEventListener('mousedown', closeOnOutsideClick);
      document.removeEventListener('keydown', closeOnEscape);
    };
  }, [open]);
  return (
    <div className="user-switch" ref={ref}>
      <button
        ref={button}
        type="button"
        className="user-btn"
        onClick={() => setOpen((wasOpen) => !wasOpen)}
        aria-expanded={open}
        aria-controls={menuId}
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
        <div className="menu" id={menuId}>
          <div className="menu-h">Act as (demo — no real sign-in)</div>
          {boot?.users.map((u) => (
            <button
              type="button"
              key={u.id}
              className={`menu-item ${u.id === userId ? 'active' : ''}`}
              aria-pressed={u.id === userId}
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
