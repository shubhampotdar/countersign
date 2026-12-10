/**
 * Notifications: the bell and inbox in the app, and email when the instance
 * can send it. Each person chooses which kinds also reach them by email; in
 * the app they see every kind.
 */
import { z } from 'zod';
import { Id, IdParam, PageQuery, Timestamp, page } from './common';
import { endpoint } from './endpoint';
import { User } from './records';

export const NotificationType = z.enum([
  /** someone asked you to review a change request */
  'review_requested',
  /** someone approved or requested changes on your change request */
  'review_submitted',
  /** a new comment thread on your change request */
  'comment',
  /** a reply in a thread you started or replied to */
  'reply',
  /** someone wrote @you in a comment */
  'mention',
  /** your approval was dismissed because a new version arrived */
  'approvals_dismissed',
  /** a change request you wrote or review was merged */
  'merged',
  /** a change request you wrote or review was closed */
  'closed',
  /** you were added to a workspace */
  'invited',
  /** checks on your change request failed or did not run */
  'checks',
]);
export type NotificationType = z.infer<typeof NotificationType>;

export const Notification = z.object({
  id: Id,
  type: NotificationType,
  createdAt: Timestamp,
  /** null while unread */
  readAt: Timestamp.nullable(),
  /** who did it; null for something the system did */
  actor: User.nullable(),
  /** a notification from a workspace you have left is not shown */
  workspace: z.object({ id: Id, name: z.string() }),
  changeRequest: z.object({ id: Id, number: z.number().int(), title: z.string() }).nullable(),
  /** the comment it is about, for comments, replies and mentions */
  commentId: Id.nullable(),
  /** one line in plain words, as the inbox and the email show it */
  text: z.string(),
});
export type Notification = z.infer<typeof Notification>;

export const NotificationPage = page(Notification);

export const NotificationQuery = PageQuery.extend({
  /** `true` lists only unread notifications */
  unread: z.enum(['true', 'false']).optional(),
});

/** Which kinds of notification are also emailed. */
export const NotificationPreferences = z.object({
  email: z.record(NotificationType, z.boolean()),
  /** false when the instance cannot send email (no SMTP): choices are kept but nothing is sent */
  emailAvailable: z.boolean(),
});
export type NotificationPreferences = z.infer<typeof NotificationPreferences>;

export const UpdateNotificationPreferencesBody = z.strictObject({
  email: z.partialRecord(NotificationType, z.boolean()),
});
export type UpdateNotificationPreferencesBody = z.infer<typeof UpdateNotificationPreferencesBody>;

/** Newest first. */
export const listNotifications = endpoint({
  method: 'GET',
  path: '/me/notifications',
  summary: 'Your notifications',
  access: 'user',
  query: NotificationQuery,
  response: NotificationPage,
});

/** Cheap enough to ask every minute, for the bell. */
export const countUnreadNotifications = endpoint({
  method: 'GET',
  path: '/me/notifications/unread-count',
  summary: 'How many of your notifications are unread',
  access: 'user',
  response: z.object({ unread: z.number().int().min(0) }),
});

export const markNotification = endpoint({
  method: 'PATCH',
  path: '/me/notifications/:id',
  summary: 'Mark a notification read or unread',
  access: 'user',
  params: z.object({ id: IdParam }),
  body: z.strictObject({ read: z.boolean() }),
  response: Notification,
});

export const markAllNotificationsRead = endpoint({
  method: 'POST',
  path: '/me/notifications/read-all',
  summary: 'Mark all your notifications read',
  access: 'user',
  response: z.object({ updated: z.number().int().min(0) }),
});

export const getNotificationPreferences = endpoint({
  method: 'GET',
  path: '/me/notification-preferences',
  summary: 'Which notifications you also get by email',
  access: 'session',
  response: NotificationPreferences,
});

/** Kinds left out keep their current setting. */
export const updateNotificationPreferences = endpoint({
  method: 'PATCH',
  path: '/me/notification-preferences',
  summary: 'Choose which notifications you also get by email',
  access: 'session',
  body: UpdateNotificationPreferencesBody,
  response: NotificationPreferences,
});
