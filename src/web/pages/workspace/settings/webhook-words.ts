/** Webhook events and delivery outcomes in words. */
import {
  MAX_PENDING_DELIVERIES,
  type DeliveredEvent,
  type Webhook,
  type WebhookDelivery,
} from '../../../../shared/api/webhooks';
import type { ApiError } from '../../../api/client';
import { wayOut, type ConflictPlan } from '../../../api/conflicts';
import { plural } from '../../../format';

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

/**
 * Why a webhook that is off offers no test and no redelivery: the server's own words for the 409
 * (`webhook_inactive`) it gives if one is asked for anyway.
 */
export const OFF_WORDS = 'This webhook is turned off, so nothing is sent to it. Turn it on first.';

/**
 * A webhook action refused with a 409 (turned off meanwhile, by someone or by the server, or
 * anything else): the webhook is shown as it is now, so no button is left that is refused again.
 */
const ON_CONFLICT: ConflictPlan<'load-again'> = {
  head_moved: 'load-again',
  main_moved: 'load-again',
  request_not_open: 'load-again',
  draft_not_active: 'load-again',
  copy_expired: 'load-again',
  merge_blocked: 'load-again',
  unresolved_conflicts: 'load-again',
  self_check_failed: 'load-again',
  already_exists: 'load-again',
  unchanged: 'load-again',
  webhook_inactive: 'load-again',
  changed_since_shown: 'load-again',
  in_progress: 'load-again',
  other: 'load-again',
};

export function refusedAsStale(error: ApiError): boolean {
  return wayOut(ON_CONFLICT, error) === 'load-again';
}

/** "3 events were not sent": the start of the dropped-events line, before since when and why. */
export function droppedWords(webhook: Pick<Webhook, 'droppedCount'>): string {
  const n = webhook.droppedCount;
  return `${plural(n, 'event')} ${n === 1 ? 'was' : 'were'} not sent`;
}

export const DROPPED_WHY = `because ${MAX_PENDING_DELIVERIES} deliveries were already waiting`;
