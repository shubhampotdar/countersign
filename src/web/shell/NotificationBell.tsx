/**
 * The way to your notifications, with how many are unread. The count is asked for again each
 * minute, which the server keeps cheap, whenever the page changes, and when a page marks
 * notifications read. The server stops counting at 100, so from there the bell
 * says "more than 99".
 */
import { useEffect, useRef, type ReactElement } from 'react';
import { Link, useLocation } from 'react-router-dom';
import { Bell } from 'lucide-react';
import { countUnreadNotifications } from '../../shared/api/notifications';
import { useApi } from '../api/hooks';
import { useOnRecount } from './unread';

/** the most the bell shows as a number; past it, "99+" */
const MOST_SHOWN = 99;

const RECOUNT_MS = 60_000;

export function NotificationBell(): ReactElement {
  const { data, reload } = useApi(countUnreadNotifications, {});
  const { pathname } = useLocation();
  useOnRecount(reload);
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
      aria-label={unread ? `Notifications, ${countWords(unread)} unread` : 'Notifications'}
      data-testid="notification-bell"
    >
      <Bell size={18} aria-hidden />
      {unread ? (
        <span className="bell-count" aria-hidden>
          {unread > MOST_SHOWN ? `${MOST_SHOWN}+` : unread}
        </span>
      ) : null}
    </Link>
  );
}

function countWords(unread: number): string {
  return unread > MOST_SHOWN ? `more than ${MOST_SHOWN}` : String(unread);
}
