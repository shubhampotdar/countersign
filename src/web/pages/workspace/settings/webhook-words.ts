/** Webhook events and delivery outcomes in words. */
import type { DeliveredEvent, WebhookDelivery } from '../../../../shared/api/webhooks';

export const EVENT_WORDS: Record<DeliveredEvent, string> = {
  'change_request.opened': 'A change request is opened',
  'change_request.updated': 'A draft under review gets a new version',
  'change_request.closed': 'A change request is closed',
  'change_request.reopened': 'A change request is reopened',
  'change_request.merged': 'A change request is merged',
  'review.submitted': 'Someone approves or asks for changes',
  'comment.created': 'Someone comments or replies',
  'check.completed': 'A check finishes',
  'file.created': 'A file is added',
  ping: 'Test delivery',
};

export const STATUS_WORDS: Record<WebhookDelivery['status'], string> = {
  pending: 'Waiting to be sent',
  delivered: 'Delivered',
  failed: 'Failed',
};

export const STATUS_TONE: Record<WebhookDelivery['status'], string> = {
  pending: 'muted',
  delivered: 'ok-text',
  failed: 'warn-text',
};
