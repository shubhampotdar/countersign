/**
 * One webhook's deliveries, newest first: what was sent, whether it arrived, and why not; a
 * failed one can be sent again (as a new delivery). Delivery happens in the background, so after a
 * test or a redelivery the list loads now and once more a moment later, and can be refreshed.
 */
import { useEffect, useRef, type ReactElement } from 'react';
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
import { EVENT_WORDS, STATUS_TONE, STATUS_WORDS, refusedAsStale } from './webhook-words';
import { BusyButton } from '../../../components/BusyButton';

/** long enough for a delivery to a receiver that answers promptly */
const SETTLE_MS = 2500;

/** Loads the list now and once more after SETTLE_MS; a newer call replaces the later load. */
function useLoadNowAndSoon(reload: () => void): () => void {
  const later = useRef<ReturnType<typeof setTimeout> | undefined>(undefined);
  const latest = useRef(reload);
  useEffect(() => {
    latest.current = reload;
  });
  useEffect(() => () => clearTimeout(later.current), []);
  return () => {
    latest.current();
    clearTimeout(later.current);
    later.current = setTimeout(() => latest.current(), SETTLE_MS);
  };
}

function outcome(delivery: WebhookDelivery): string {
  const parts = [`${delivery.attempts} ${delivery.attempts === 1 ? 'try' : 'tries'}`];
  if (delivery.responseStatus !== null) parts.push(`answered ${delivery.responseStatus}`);
  if (delivery.durationMs !== null) parts.push(`${delivery.durationMs} ms`);
  return parts.join(' · ');
}

export function WebhookDeliveries({
  webhookId,
  sent,
  offReasonId,
  onRefusedAsOff,
}: {
  webhookId: number;
  /** how many tests were sent from here: each one loads the list again */
  sent: number;
  /** while the webhook is off: the element saying why nothing can be sent again */
  offReasonId: string | undefined;
  /** the server refused a redelivery because the webhook was turned off meanwhile */
  onRefusedAsOff: () => void;
}): ReactElement {
  const toast = useToast();
  const deliveries = usePages(listWebhookDeliveries, { params: { id: webhookId } });
  const resending = useAction();
  const loadAgain = useLoadNowAndSoon(deliveries.reload);
  // opened by a test: that one counts too, so the later load still comes
  const seen = useRef(0);
  useEffect(() => {
    if (sent === seen.current) return;
    seen.current = sent;
    loadAgain();
  }, [sent, loadAgain]);
  const resend = (delivery: WebhookDelivery): Promise<boolean> =>
    resending.run(
      async () => {
        await call(redeliverWebhookDelivery, { params: { id: delivery.id } });
        toast('ok', 'Sent again as a new delivery');
        loadAgain();
      },
      (error) => {
        if (!refusedAsStale(error)) return false;
        toast('error', error.message);
        onRefusedAsOff();
        return true;
      },
    );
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
            <BusyButton
              type="button"
              className="btn sm"
              busy={resending.busy}
              failed={resending.failed}
              disabled={offReasonId !== undefined}
              aria-describedby={offReasonId}
              onClick={() => void resend(delivery)}
            >
              <RotateCcw size={13} aria-hidden /> Send again
            </BusyButton>
          ) : null}
        </div>
      ))}
      <div className="list-item">
        <button type="button" className="btn sm" onClick={deliveries.reload}>
          Refresh deliveries
        </button>
      </div>
      <MoreButton more={deliveries.more} busy={deliveries.loadingMore} error={deliveries.error} />
    </div>
  );
}
