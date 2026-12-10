/** Email the server sends (D18): queued in the database and sent by mail/sender.ts. */
import { APP_NAME } from '../../shared/glossary';
import type { Db } from '../db';

export interface Email {
  to: string;
  subject: string;
  text: string;
}

/** Queue an email; it goes out within seconds when the instance has an SMTP server. */
export function queueEmail(db: Db, email: Email): void {
  db.emailOutbox.add({
    to: email.to,
    // one line, whatever a workspace or title holds
    subject: email.subject.replace(/[\r\n]+/g, ' ').slice(0, 200),
    text: `${email.text}\n\n—\n${APP_NAME}`,
  });
}
