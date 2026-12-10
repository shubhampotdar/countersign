/**
 * Sends the email queued in the database (D18) through the instance's SMTP
 * server, a few at a time, retrying a failure after 1, 5, 30 minutes and 2
 * hours before giving it up. What the mail server answered is never logged:
 * it can quote addresses and passwords. The log says which email failed and
 * the class of the error.
 */
import { createTransport, type Transporter } from 'nodemailer';
import type SMTPTransport from 'nodemailer/lib/smtp-transport';
import { isLoopback } from '../config';
import type { Db } from '../db';
import type { EmailRow } from '../db/tables/email-outbox';
import type { Logger } from '../log';

const MINUTE_MS = 60_000;
const RETRY_AFTER_MS = [MINUTE_MS, 5 * MINUTE_MS, 30 * MINUTE_MS, 120 * MINUTE_MS];
const BATCH = 20;
const POLL_MS = 5_000;
/** Sent and failed email is kept this long, then forgotten. */
const KEEP_MS = 30 * 24 * 60 * MINUTE_MS;

export interface MailSettings {
  smtpUrl: string;
  from: string;
}

/** Whatever sends one message: SMTP in the server, a list in tests. */
export type Send = (message: {
  from: string;
  to: string;
  subject: string;
  text: string;
}) => Promise<void>;

/** How to reach the SMTP server of `smtpUrl`. */
export function transportOptions(smtpUrl: string): SMTPTransport.Options {
  const url = new URL(smtpUrl);
  const secure = url.protocol === 'smtps:';
  const host = url.hostname.replace(/^\[|\]$/g, '');
  return {
    host,
    port: url.port ? Number(url.port) : secure ? 465 : 587,
    secure,
    // without smtps, STARTTLS is required, as the email carries sign-in links; a relay on this
    // machine is reached without leaving it, so it may go without
    requireTLS: !secure && !isLoopback(host),
    auth: url.username
      ? { user: decodeURIComponent(url.username), pass: decodeURIComponent(url.password) }
      : undefined,
    connectionTimeout: 10_000,
    greetingTimeout: 10_000,
    socketTimeout: 20_000,
  };
}

export function smtpSend(settings: MailSettings): Send {
  const transport: Transporter = createTransport(transportOptions(settings.smtpUrl));
  return async (message) => {
    await transport.sendMail(message);
  };
}

/** One pass over the email that is due. Returns how many were sent. */
export async function sendDue(
  db: Db,
  from: string,
  send: Send,
  log: Logger,
  now = Date.now(),
): Promise<number> {
  let sent = 0;
  for (const email of db.emailOutbox.due(new Date(now).toISOString(), BATCH)) {
    try {
      await send({ from, to: email.toAddress, subject: email.subject, text: email.text });
      db.emailOutbox.sent(email.id);
      sent++;
    } catch (error) {
      const wait = RETRY_AFTER_MS[email.attempts];
      db.emailOutbox.failed(
        email.id,
        wait === undefined ? null : new Date(now + wait).toISOString(),
      );
      log.warn(
        wait === undefined ? 'Gave up sending an email' : 'Could not send an email; will try again',
        {
          emailId: email.id,
          attempts: email.attempts + 1,
          errorClass: error instanceof Error ? error.name : typeof error,
        },
      );
    }
  }
  return sent;
}

/** Send queued email every few seconds until stopped. */
export function startSending(
  db: Db,
  settings: MailSettings,
  log: Logger,
  send = smtpSend(settings),
): () => void {
  let busy = false;
  const tick = async (): Promise<void> => {
    if (busy) return;
    busy = true;
    try {
      await sendDue(db, settings.from, send, log);
      db.emailOutbox.prune(new Date(Date.now() - KEEP_MS).toISOString());
    } catch (error) {
      log.error('The email sender stopped a pass', {
        errorClass: error instanceof Error ? error.name : typeof error,
      });
    } finally {
      busy = false;
    }
  };
  const timer = setInterval(() => void tick(), POLL_MS);
  timer.unref();
  return () => clearInterval(timer);
}

export type { EmailRow };
