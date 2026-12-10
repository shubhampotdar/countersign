/**
 * Routes for a person's own notifications and their email choices (D18).
 * Everything is about the person asking: there is no id of anyone else to
 * name, and one from a workspace they have left is never listed or changed.
 */
import * as api from '../../shared/api/notifications';
import type { IdentityCore } from '../auth/core';
import type { NotificationRow } from '../db/tables/notifications';
import { HttpError } from '../errors';
import { emailWanted } from '../notify/notifications';
import type { Workflow } from '../workflow';
import { SIGNED_IN } from './access';
import { FIRST_DESCENDING, keyFrom, mapPage, pageOf } from './pages';
import { type Route, route } from './route';

/** The bell counts up to this; past it, it shows "99+". */
const UNREAD_CAP = 100;

export function notificationRoutes(wf: Workflow, identity: IdentityCore): Route[] {
  const { db } = wf;

  const view = (n: NotificationRow): api.Notification => {
    const cr = n.crId === null ? undefined : db.changeRequests.get(n.crId);
    const actor = n.actorId === null ? undefined : db.users.get(n.actorId);
    return {
      id: n.id,
      type: n.type as api.NotificationType,
      createdAt: n.createdAt,
      readAt: n.readAt,
      actor: actor ?? null,
      workspace: { id: n.workspaceId, name: wf.workspace(n.workspaceId).name },
      changeRequest: cr ? { id: cr.id, number: cr.number, title: cr.title } : null,
      commentId: n.commentId,
      text: n.text,
    };
  };

  const preferences = (userId: string): api.NotificationPreferences => ({
    email: Object.fromEntries(
      api.NotificationType.options.map((type) => [type, emailWanted(db, userId, type)]),
    ) as api.NotificationPreferences['email'],
    emailAvailable: identity.settings.email === true,
  });

  return [
    route(api.listNotifications, SIGNED_IN, ({ query, actor }) =>
      mapPage(
        pageOf(
          db.notifications.page(
            actor(),
            keyFrom(query.cursor, FIRST_DESCENDING),
            query.limit + 1,
            query.unread === 'true',
          ),
          query.limit,
          (n) => n.id,
        ),
        view,
      ),
    ),

    route(api.countUnreadNotifications, SIGNED_IN, ({ actor }) => ({
      unread: db.notifications.countUnread(actor(), UNREAD_CAP),
    })),

    route(api.markNotification, SIGNED_IN, ({ params, body, actor }) => {
      // someone else's, or one from a workspace left, is not found
      if (!db.notifications.get(actor(), params.id))
        throw new HttpError('not_found', 'Notification not found');
      db.notifications.setRead(actor(), params.id, body.read);
      const updated = db.notifications.get(actor(), params.id);
      if (!updated) throw new HttpError('not_found', 'Notification not found');
      return view(updated);
    }),

    route(api.markAllNotificationsRead, SIGNED_IN, ({ actor }) => ({
      updated: db.notifications.markAllRead(actor()),
    })),

    route(api.getNotificationPreferences, SIGNED_IN, ({ actor }) => preferences(actor())),

    route(api.updateNotificationPreferences, SIGNED_IN, ({ body, actor }) => {
      db.tx(() => {
        for (const [type, email] of Object.entries(body.email))
          if (email !== undefined) db.notifications.setPreference(actor(), type, email);
      });
      return preferences(actor());
    }),
  ];
}
