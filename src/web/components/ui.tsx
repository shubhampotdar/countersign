/** Small building blocks every page uses: people, times, status pills, file icons and tabs. */
import type { KeyboardEvent, ReactElement, ReactNode } from 'react';
import { CircleDot, CircleSlash, FileSpreadsheet, FileText, GitMerge } from 'lucide-react';
import type { FileKind } from '../../engine/browser';
import type { RequestStatus, User } from '../../shared/api/records';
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

/** Keys that move between tabs: the next or previous one, wrapping, or the first or last. */
const TAB_KEYS: Record<string, (index: number, count: number) => number> = {
  ArrowRight: (i, n) => (i + 1) % n,
  ArrowLeft: (i, n) => (i - 1 + n) % n,
  Home: () => 0,
  End: (_i, n) => n - 1,
};

function moveBetweenTabs(e: KeyboardEvent<HTMLButtonElement>): void {
  const step = TAB_KEYS[e.key];
  const list = e.currentTarget.parentElement;
  if (!step || !list) return;
  const tabs = [...list.querySelectorAll<HTMLElement>('[role="tab"]')];
  const index = tabs.indexOf(e.currentTarget);
  e.preventDefault();
  const next = tabs[step(index, tabs.length)];
  next.focus();
  next.click();
}

/**
 * The tabs of a page whose tabs live in component state rather than the address. Only the selected
 * tab is in the Tab order; the arrow keys, Home and End move between tabs and select them.
 */
export function TabList({ label, children }: { label: string; children: ReactNode }): ReactElement {
  return (
    <div className="tabs" role="tablist" aria-label={label}>
      {children}
    </div>
  );
}

/** One tab of a TabList. */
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
      role="tab"
      aria-selected={tab === current}
      tabIndex={tab === current ? 0 : -1}
      className={`tab ${tab === current ? 'active' : ''}`}
      onClick={() => onSelect(tab)}
      onKeyDown={moveBetweenTabs}
      data-testid={testId}
    >
      {children}
    </button>
  );
}
