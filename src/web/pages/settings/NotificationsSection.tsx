/**
 * Which notifications also come by email. Every kind is always in the app's inbox. When this
 * server cannot send email the choices are kept, for when it can, and the page says so.
 */
import type { ReactElement } from 'react';
import {
  NotificationType,
  getNotificationPreferences,
  updateNotificationPreferences,
} from '../../../shared/api/notifications';
import { call } from '../../api/call';
import { useAction, useApi } from '../../api/hooks';
import { PageState } from '../../components/states';
import { NOTIFICATION_WORDS } from '../notifications/notification-words';

/** the server's limit on notification emails to one address (MAX_NOTIFICATION_EMAILS_PER_HOUR) */
const EMAILS_PER_HOUR = 20;

export function NotificationsSection(): ReactElement {
  const { data, error, reload } = useApi(getNotificationPreferences, {});
  const saving = useAction();
  if (!data) return <PageState error={error} onRetry={reload} />;
  const choose = (type: NotificationType, wanted: boolean): Promise<boolean> =>
    saving.run(async () => {
      await call(updateNotificationPreferences, { body: { email: { [type]: wanted } } });
      reload();
    });
  return (
    <div className="card-b col" style={{ gap: 12 }}>
      <div className="small muted">
        Everything reaches your inbox in the app. Choose what also comes by email. At most{' '}
        {EMAILS_PER_HOUR} emails an hour reach you; the rest wait here in the app.
      </div>
      {data.emailAvailable ? null : (
        <div className="banner info small" data-testid="email-unavailable">
          This server cannot send email, so none is sent. Your choices are kept for when it can.
        </div>
      )}
      {/* busy, the boxes keep the focus and say so; a box pressed meanwhile is ignored */}
      <fieldset
        className="plain-fieldset col"
        style={{ gap: 6 }}
        aria-busy={saving.busy || undefined}
      >
        <legend className="bold">Email me when</legend>
        {NotificationType.options.map((type) => (
          <label key={type} className="toggle">
            <input
              type="checkbox"
              checked={data.email[type] ?? false}
              aria-disabled={saving.busy || undefined}
              onChange={(e) => {
                if (!saving.busy) void choose(type, e.target.checked);
              }}
            />{' '}
            {NOTIFICATION_WORDS[type]}
          </label>
        ))}
      </fieldset>
    </div>
  );
}
