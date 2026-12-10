/**
 * The way to your notifications, with how many are unread. The count is asked for again each
 * minute, which the server keeps cheap, and whenever the page changes.
 */
import { useEffect, useRef, type ReactElement } from 'react';
import { Link, useLocation } from 'react-router-dom';
import { Bell } from 'lucide-react';
import { countUnreadNotifications } from '../../shared/api/notifications';
import { useApi } from '../api/hooks';

const RECOUNT_MS = 60_000;

export function NotificationBell(): ReactElement {
  const { data, reload } = useApi(countUnreadNotifications, {});
  const { pathname } = useLocation();
  useEffect(() => {
    const timer = window.setInterval(reload, RECOUNT_MS);
    return () => window.clearInterval(timer);
  }, [reload]);
  // reading notifications on a page changes the count: asked again on leaving it. Not on the first
  // render, which has just asked: a second request then disturbed pages that act on arrival (the
  // invitation page's join after signing in).
  const countedAt = useRef(pathname);
  useEffect(() => {
    if (countedAt.current === pathname) return;
    countedAt.current = pathname;
    reload();
  }, [pathname, reload]);
  const unread = data?.unread ?? 0;
  return (
    <Link
      to="/notifications"
      className="bell"
      aria-label={unread ? `Notifications, ${unread} unread` : 'Notifications'}
      data-testid="notification-bell"
    >
      <Bell size={18} aria-hidden />
      {unread ? (
        <span className="bell-count" aria-hidden>
          {unread > 99 ? '99+' : unread}
        </span>
      ) : null}
    </Link>
  );
}
