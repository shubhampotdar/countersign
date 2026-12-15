/**
 * Your notifications, newest first: all, or only the unread. Opening one marks it read and goes
 * to what it is about; each can be marked read or unread, or all read at once.
 */
import { useState, type ReactElement } from 'react';
import { recountUnread } from '../../shell/unread';
import { Link, useNavigate } from 'react-router-dom';
import { CheckCheck } from 'lucide-react';
import {
  listNotifications,
  markAllNotificationsRead,
  markNotification,
  type Notification,
} from '../../../shared/api/notifications';
import { call } from '../../api/call';
import { useAction } from '../../api/hooks';
import { usePages } from '../../api/usePages';
import { MoreButton } from '../../components/MoreButton';
import { Empty, ErrorState } from '../../components/states';
import { Avatar, Time } from '../../components/ui';
import { useCrumbs } from '../../crumbs';
import { useToast } from '../../toast';
import { BusyButton } from '../../components/BusyButton';

/** Where a notification leads: its change request (at its comment), else its workspace. */
function targetOf(notification: Notification): string {
  const cr = notification.changeRequest;
  if (!cr) return `/w/${notification.workspace.id}`;
  return notification.commentId ? `/cr/${cr.id}#comment-${notification.commentId}` : `/cr/${cr.id}`;
}

function NotificationRow({
  notification,
  onChanged,
}: {
  notification: Notification;
  onChanged: () => void;
}): ReactElement {
  const navigate = useNavigate();
  const marking = useAction();
  const unread = notification.readAt === null;
  const mark = (read: boolean): Promise<boolean> =>
    marking.run(async () => {
      await call(markNotification, { params: { id: notification.id }, body: { read } });
      recountUnread();
      onChanged();
    });
  return (
    <div className={`list-item notification ${unread ? 'unread' : ''}`} data-testid="notification">
      <Avatar user={notification.actor} size="sm" />
      <div className="grow" style={{ minWidth: 0 }}>
        <Link
          to={targetOf(notification)}
          onClick={(e) => {
            if (!unread) return;
            // marked read before leaving, so the count is right on the page it opens
            e.preventDefault();
            void mark(true).then(() => navigate(targetOf(notification)));
          }}
        >
          {unread ? <span className="sr-only">Unread: </span> : null}
          {notification.text}
        </Link>
        <div className="small muted">
          {notification.workspace.name} · <Time iso={notification.createdAt} />
        </div>
      </div>
      <BusyButton
        type="button"
        className="btn ghost sm"
        busy={marking.busy}
        failed={marking.failed}
        onClick={() => void mark(unread)}
      >
        {unread ? 'Mark read' : 'Mark unread'}
      </BusyButton>
    </div>
  );
}

export function NotificationsPage(): ReactElement {
  useCrumbs([{ label: 'Notifications' }]);
  const toast = useToast();
  const [onlyUnread, setOnlyUnread] = useState(false);
  const notifications = usePages(listNotifications, {
    query: onlyUnread ? { unread: 'true' } : {},
  });
  const markingAll = useAction();
  const markAll = (): Promise<boolean> =>
    markingAll.run(async () => {
      const { updated } = await call(markAllNotificationsRead, {});
      toast('ok', updated ? `${updated} marked read` : 'Nothing was unread');
      recountUnread();
      notifications.reload();
    });
  return (
    <div className="page" style={{ maxWidth: 820 }}>
      <div className="ph">
        <div className="grow">
          <h1>Notifications</h1>
        </div>
        <div className="actions">
          <fieldset className="seg plain-fieldset">
            <legend className="sr-only">Show</legend>
            <button type="button" aria-pressed={!onlyUnread} onClick={() => setOnlyUnread(false)}>
              All
            </button>
            <button type="button" aria-pressed={onlyUnread} onClick={() => setOnlyUnread(true)}>
              Unread
            </button>
          </fieldset>
          <BusyButton
            type="button"
            className="btn"
            busy={markingAll.busy}
            failed={markingAll.failed}
            onClick={() => void markAll()}
          >
            <CheckCheck size={15} aria-hidden /> Mark all read
          </BusyButton>
        </div>
      </div>
      <div className="card">
        {notifications.error && !notifications.items ? (
          <div className="card-b">
            <ErrorState error={notifications.error} onRetry={notifications.reload} />
          </div>
        ) : null}
        <div className="list">
          {notifications.items?.length === 0 ? (
            <Empty>{onlyUnread ? 'Nothing unread.' : 'No notifications yet.'}</Empty>
          ) : null}
          {notifications.items?.map((notification) => (
            <NotificationRow
              key={notification.id}
              notification={notification}
              onChanged={notifications.reload}
            />
          ))}
        </div>
        <MoreButton
          more={notifications.more}
          busy={notifications.loadingMore}
          error={notifications.error}
        />
      </div>
    </div>
  );
}
