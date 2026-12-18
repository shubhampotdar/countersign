/** Each kind of notification in words, as the email choices list them. */
import type { NotificationType } from '../../../shared/api/notifications';

export const NOTIFICATION_WORDS: Record<NotificationType, string> = {
  review_requested: 'Someone asks you to review',
  review_submitted: 'Someone reviews your change request',
  comment: 'A new comment on your change request',
  reply: 'A reply in a conversation you are in',
  mention: 'Someone mentions you',
  approvals_dismissed:
    'Your approval is dismissed: a new version is added, or the file’s row key is changed',
  merged: 'A change request you are on is merged',
  closed: 'A change request you are on is closed',
  invited: 'You are added to a workspace',
  checks: 'Checks fail or do not run',
};
