/**
 * One webhook's deliveries, newest first: what was sent, whether it arrived, and why not; a
 * failed one can be sent again (as a new delivery).
 */
import type { ReactElement } from 'react';
import { RotateCcw } from 'lucide-react';
import {
  listWebhookDeliveries,
  redeliverWebhookDelivery,
  type WebhookDelivery,
} from '../../../../shared/api/webhooks';
import { call } from '../../../api/call';
import { useAction } from '../../../api/hooks';
import { usePages } from '../../../api/usePages';
import { MoreButton } from '../../../components/MoreButton';
import { ErrorState } from '../../../components/states';
import { Time } from '../../../components/ui';
import { useToast } from '../../../toast';
import { EVENT_WORDS, STATUS_TONE, STATUS_WORDS } from './webhook-words';

function outcome(delivery: WebhookDelivery): string {
  const parts = [`${delivery.attempts} ${delivery.attempts === 1 ? 'try' : 'tries'}`];
  if (delivery.responseStatus !== null) parts.push(`answered ${delivery.responseStatus}`);
  if (delivery.durationMs !== null) parts.push(`${delivery.durationMs} ms`);
  return parts.join(' · ');
}

export function WebhookDeliveries({ webhookId }: { webhookId: number }): ReactElement {
  const toast = useToast();
  const deliveries = usePages(listWebhookDeliveries, { params: { id: webhookId } });
  const resending = useAction();
  const resend = (delivery: WebhookDelivery): Promise<boolean> =>
    resending.run(async () => {
      await call(redeliverWebhookDelivery, { params: { id: delivery.id } });
      toast('ok', 'Sent again as a new delivery');
      deliveries.reload();
    });
  if (deliveries.error && !deliveries.items) {
    return <ErrorState error={deliveries.error} onRetry={deliveries.reload} />;
  }
  return (
    <div className="list webhook-deliveries">
      {deliveries.items?.length === 0 ? (
        <div className="list-item small muted">Nothing sent yet.</div>
      ) : null}
      {deliveries.items?.map((delivery) => (
        <div className="list-item small" key={delivery.id} data-testid="delivery">
          <div className="grow" style={{ minWidth: 0 }}>
            <div>
              <b className={STATUS_TONE[delivery.status]}>{STATUS_WORDS[delivery.status]}</b> ·{' '}
              {EVENT_WORDS[delivery.event]} · <Time iso={delivery.createdAt} />
              {delivery.redeliveryOf ? ' · sent again' : ''}
            </div>
            <div className="muted">
              {outcome(delivery)}
              {delivery.nextAttemptAt ? (
                <>
                  {' '}
                  · next try <Time iso={delivery.nextAttemptAt} />
                </>
              ) : null}
            </div>
            {delivery.error ? <div className="warn-text">{delivery.error}</div> : null}
          </div>
          {delivery.status === 'failed' ? (
            <button
              type="button"
              className="btn sm"
              disabled={resending.busy}
              onClick={() => void resend(delivery)}
            >
              <RotateCcw size={13} aria-hidden /> Send again
            </button>
          ) : null}
        </div>
      ))}
      <MoreButton more={deliveries.more} busy={deliveries.loadingMore} error={deliveries.error} />
    </div>
  );
}
