/** Small building blocks every page uses: people, times, status pills, loading and error states, the modal. */
import { useEffect, useRef, type ReactElement, type ReactNode, type RefObject } from 'react';
import {
  AlertCircle,
  CircleDot,
  CircleSlash,
  FileSpreadsheet,
  FileText,
  GitMerge,
  Loader2,
  X,
} from 'lucide-react';
import type { FileKind } from '../../engine/browser';
import type { RequestStatus, User } from '../../shared/api-types';
import { absTime, relTime } from '../format';
import { useSession } from '../session';

/** Shown for someone the demo does not know (a deleted or unseeded user). */
const UNKNOWN_AVATAR_COLOR = '#9aa3b2';

export function Avatar({ user, size }: { user?: User | null; size?: 'sm' | 'lg' }): ReactElement {
  const className = `avatar ${size ?? ''}`;
  if (!user) {
    return (
      <span className={className} style={{ background: UNKNOWN_AVATAR_COLOR }}>
        ?
      </span>
    );
  }
  return (
    <span
      className={className}
      style={{ background: user.color }}
      title={`${user.name} · ${user.title}`}
    >
      {user.initials}
    </span>
  );
}

export function Person({
  id,
  withAvatar = true,
}: {
  id: string;
  withAvatar?: boolean;
}): ReactElement {
  const { users } = useSession();
  const user = users[id];
  return (
    <span className="row" style={{ gap: 6, display: 'inline-flex' }}>
      {withAvatar ? <Avatar user={user} size="sm" /> : null}
      <b>{user?.name ?? id}</b>
    </span>
  );
}

export function Time({ iso }: { iso: string }): ReactElement {
  return (
    <time dateTime={iso} title={absTime(iso)}>
      {relTime(iso)}
    </time>
  );
}

const STATUS_PILL: Record<RequestStatus, { icon: ReactElement; label: string }> = {
  open: { icon: <CircleDot size={14} />, label: 'Open' },
  merged: { icon: <GitMerge size={14} />, label: 'Merged' },
  closed: { icon: <CircleSlash size={14} />, label: 'Closed' },
};

export function StatusPill({ status }: { status: RequestStatus }): ReactElement {
  const { icon, label } = STATUS_PILL[status];
  return (
    <span className={`pill ${status}`}>
      {icon}
      {label}
    </span>
  );
}

export function FileIcon({ kind, small }: { kind: FileKind; small?: boolean }): ReactElement {
  const size = small ? 14 : 19;
  return (
    <span className={`file-ic ${kind} ${small ? 'sm' : ''}`}>
      {kind === 'xlsx' ? <FileSpreadsheet size={size} /> : <FileText size={size} />}
    </span>
  );
}

export function Loading({ label = 'Loading…' }: { label?: string }): ReactElement {
  return (
    <div className="empty row" style={{ justifyContent: 'center' }}>
      <Loader2 size={16} className="spin" /> {label}
    </div>
  );
}

export function ErrorBox({ error }: { error: string }): ReactElement {
  return (
    <div className="banner bad">
      <AlertCircle size={18} /> <div>{error}</div>
    </div>
  );
}

/** One tab of a page whose tabs live in component state rather than the address. */
export function TabButton<Tab extends string>({
  tab,
  current,
  onSelect,
  testId,
  children,
}: {
  tab: Tab;
  current: Tab;
  onSelect: (tab: Tab) => void;
  testId?: string;
  children: ReactNode;
}): ReactElement {
  return (
    <button
      type="button"
      className={`tab ${tab === current ? 'active' : ''}`}
      onClick={() => onSelect(tab)}
      data-testid={testId}
    >
      {children}
    </button>
  );
}

/** Focus an element once it is on screen (the first field of a modal). */
export function useFocusOnMount<T extends HTMLElement>(): RefObject<T | null> {
  const ref = useRef<T>(null);
  useEffect(() => {
    ref.current?.focus();
  }, []);
  return ref;
}

export function Modal({
  title,
  onClose,
  children,
  footer,
  width,
}: {
  title: ReactNode;
  onClose: () => void;
  children: ReactNode;
  footer?: ReactNode;
  width?: number;
}): ReactElement {
  useEffect(() => {
    const closeOnEscape = (e: KeyboardEvent): void => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', closeOnEscape);
    return () => window.removeEventListener('keydown', closeOnEscape);
  }, [onClose]);
  return (
    // the backdrop is only a mouse shortcut for Close; keyboard users have Escape and the Close button
    <div
      className="modal-bg"
      role="presentation"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      {/* opened in place rather than with showModal(): the backdrop and Escape are handled here */}
      <dialog open className="modal" style={width ? { width } : undefined} aria-modal="true">
        <div className="modal-h">
          <h2 className="grow">{title}</h2>
          <button type="button" className="btn ghost sm" onClick={onClose} aria-label="Close">
            <X size={16} />
          </button>
        </div>
        <div className="modal-b">{children}</div>
        {footer ? <div className="modal-f">{footer}</div> : null}
      </dialog>
    </div>
  );
}
