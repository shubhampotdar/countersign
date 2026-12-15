/** Small building blocks every page uses: people, times, status pills, file icons and tabs. */
import type { KeyboardEvent, ReactElement, ReactNode } from 'react';
import { CircleDot, CircleSlash, FileSpreadsheet, FileText, GitMerge } from 'lucide-react';
import type { FileKind } from '../../engine/browser';
import type { RequestStatus, User } from '../../shared/api/records';
import { absTime, relTime } from '../format';
import { nameOf, usePeople } from '../people';
import { heldModifier } from '../keyboard';

/** Shown for someone no record on screen names (a removed account, say). */
const UNKNOWN_AVATAR_COLOR = 'var(--neutral)';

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

/** A person by name: from the record an answer carries, or by id among the page's people. */
export function Person(
  props: { withAvatar?: boolean } & ({ id: string } | { user: User }),
): ReactElement {
  const withAvatar = props.withAvatar ?? true;
  return 'user' in props ? (
    <PersonView user={props.user} withAvatar={withAvatar} />
  ) : (
    <PersonById id={props.id} withAvatar={withAvatar} />
  );
}

function PersonById({ id, withAvatar }: { id: string; withAvatar: boolean }): ReactElement {
  return <PersonView user={usePeople()(id)} withAvatar={withAvatar} />;
}

function PersonView({
  user,
  withAvatar,
}: {
  user: User | undefined;
  withAvatar: boolean;
}): ReactElement {
  return (
    <span className="row" style={{ gap: 6, display: 'inline-flex' }}>
      {withAvatar ? <Avatar user={user} size="sm" /> : null}
      <b>{nameOf(user)}</b>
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
  if (!step || !list || heldModifier(e)) return;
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
