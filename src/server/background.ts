/**
 * Work the server does beside answering requests: notifications (D18) and
 * their email, and webhook deliveries (D19). Notifications and deliveries are
 * written in the transaction of the event that caused them; the senders send
 * what is queued and are stopped at shutdown, before the database closes.
 * The demo sends nothing: it has no email and no webhooks.
 */
import type { Config } from './config';
import { appOrigin } from './config';
import type { Logger } from './log';
import { startSending } from './mail/sender';
import { startNotifying } from './notify/notifications';
import type { Services } from './services';
import { startDispatching } from './webhooks/dispatch';
import { startSender } from './webhooks/sender';

/** What routes need of the webhook sender. */
export interface WebhookControl {
  /** webhooks may reach private, loopback and link-local addresses */
  allowPrivate: boolean;
  /** look for deliveries due now */
  wake(): void;
}

/** No sender yet (scripts, tests): deliveries wait in the queue. */
export function idleWebhooks(allowPrivate = false): WebhookControl {
  return { allowPrivate, wake: () => undefined };
}

export type BackgroundConfig = Pick<
  Config,
  'demo' | 'email' | 'webhooksAllowPrivate' | 'baseUrl' | 'host' | 'port'
>;

/** Start notifying, dispatching and sending; returns a function that stops all of it. */
export function startBackground(
  services: Pick<Services, 'db' | 'wf' | 'webhooks'>,
  config: BackgroundConfig,
  log: Logger,
): () => void {
  const { db, wf } = services;
  const listen = wf.records.listen.bind(wf.records);
  const origin = appOrigin(config);
  const stops: Array<() => void> = [
    startNotifying(db, listen, { email: config.email !== null, origin }, log),
  ];
  if (config.email) stops.push(startSending(db, config.email, log));
  if (!config.demo) {
    const sender = startSender(db, { allowPrivate: config.webhooksAllowPrivate }, log);
    services.webhooks.wake = sender.wake;
    stops.push(sender.stop);
    stops.push(startDispatching(db, listen, origin, sender.wake, log));
  }
  return () => {
    for (const stop of stops.toReversed()) stop();
    services.webhooks.wake = () => undefined;
  };
}
