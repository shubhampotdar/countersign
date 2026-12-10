/**
 * Webhooks, for a workspace's owners (`administer`): where to tell another system what happens
 * here. Adding one or replacing its secret shows the secret once, with how deliveries are signed
 * so the receiver can check them. Each webhook can be paused, tested, removed, and its deliveries
 * read and sent again.
 */
import { useId, useState, type ReactElement } from 'react';
import { Webhook as WebhookIcon } from 'lucide-react';
import {
  CreateWebhookBody,
  WebhookEvent,
  createWebhook,
  deleteWebhook,
  listWebhooks,
  pingWebhook,
  rotateWebhookSecret,
  updateWebhook,
  type Webhook,
} from '../../../../shared/api/webhooks';
import { call } from '../../../api/call';
import { useAction, useApi } from '../../../api/hooks';
import { ConfirmDialog } from '../../../components/ConfirmDialog';
import { OneTimeSecret } from '../../../components/OneTimeSecret';
import { ErrorState } from '../../../components/states';
import { Time } from '../../../components/ui';
import { FormFailure, TextField } from '../../../identity/fields';
import { useCheckedForm } from '../../../identity/form';
import { useToast } from '../../../toast';
import { WebhookDeliveries } from './WebhookDeliveries';
import { EVENT_WORDS, STATUS_TONE, STATUS_WORDS } from './webhook-words';

/** How a receiver checks a delivery came from here: the scheme in the contract's own words. */
function SigningScheme(): ReactElement {
  return (
    <details className="small">
      <summary>How deliveries are signed</summary>
      <div className="col mt-sm" style={{ gap: 4 }}>
        <div>
          Each delivery is a POST of JSON. The header <code>X-Countersign-Signature</code> holds{' '}
          <code>sha256=</code> and the hex HMAC-SHA256 of the exact body bytes under the secret:
          compute it the same way and compare before trusting the body.
        </div>
        <div>
          <code>X-Countersign-Event</code> names the event and <code>X-Countersign-Delivery</code>{' '}
          the delivery (a delivery sent again has a new one). A 2xx answer within 10 seconds counts
          as delivered; redirects are not followed. A failed delivery is tried again after 1, 5 and
          30 minutes, then 2 and 6 hours.
        </div>
      </div>
    </details>
  );
}

function EventChoices({
  chosen,
  onChange,
}: {
  chosen: readonly WebhookEvent[];
  onChange: (events: WebhookEvent[]) => void;
}): ReactElement {
  const toggle = (event: WebhookEvent): void =>
    onChange(chosen.includes(event) ? chosen.filter((e) => e !== event) : [...chosen, event]);
  return (
    <fieldset className="webhook-events">
      <legend className="small bold">Send when</legend>
      {WebhookEvent.options.map((event) => (
        <label key={event} className="row small" style={{ gap: 6 }}>
          <input type="checkbox" checked={chosen.includes(event)} onChange={() => toggle(event)} />
          {EVENT_WORDS[event]}
        </label>
      ))}
    </fieldset>
  );
}

function WebhookRow({
  webhook,
  onChanged,
  onSecret,
}: {
  webhook: Webhook;
  onChanged: () => void;
  onSecret: (secret: string) => void;
}): ReactElement {
  const toast = useToast();
  const acting = useAction();
  const [showDeliveries, setShowDeliveries] = useState(false);
  const [removing, setRemoving] = useState(false);
  const deliveriesId = useId();
  const act = (work: () => Promise<void>): Promise<boolean> => acting.run(work);
  const setActive = (): Promise<boolean> =>
    act(async () => {
      await call(updateWebhook, { params: { id: webhook.id }, body: { active: !webhook.active } });
      toast('ok', webhook.active ? 'Webhook paused' : 'Webhook resumed');
      onChanged();
    });
  const ping = (): Promise<boolean> =>
    act(async () => {
      await call(pingWebhook, { params: { id: webhook.id } });
      toast('ok', 'Test delivery queued');
      setShowDeliveries(true);
    });
  const rotate = (): Promise<boolean> =>
    act(async () => {
      const replaced = await call(rotateWebhookSecret, { params: { id: webhook.id } });
      onSecret(replaced.secret);
    });
  const remove = (): Promise<boolean> =>
    act(async () => {
      await call(deleteWebhook, { params: { id: webhook.id } });
      toast('ok', 'Webhook removed');
      setRemoving(false);
      onChanged();
    });
  return (
    <div className="list-item col" style={{ alignItems: 'stretch' }} data-testid="webhook">
      <div className="row" style={{ flexWrap: 'wrap', gap: 8 }}>
        <div className="grow" style={{ minWidth: 0 }}>
          <div className="bold mono ellipsis">{webhook.url}</div>
          <div className="small muted">
            {webhook.description ? `${webhook.description} · ` : ''}
            {webhook.events.length} {webhook.events.length === 1 ? 'event' : 'events'} ·{' '}
            {webhook.active ? 'active' : 'paused'}
            {webhook.lastDelivery ? (
              <>
                {' '}
                · last:{' '}
                <span className={STATUS_TONE[webhook.lastDelivery.status]}>
                  {STATUS_WORDS[webhook.lastDelivery.status].toLowerCase()}
                </span>{' '}
                <Time iso={webhook.lastDelivery.at} />
              </>
            ) : null}
          </div>
        </div>
        <button
          type="button"
          className="btn sm"
          aria-expanded={showDeliveries}
          aria-controls={deliveriesId}
          onClick={() => setShowDeliveries((shown) => !shown)}
        >
          Deliveries
        </button>
        <button type="button" className="btn sm" disabled={acting.busy} onClick={() => void ping()}>
          Send a test
        </button>
        <button
          type="button"
          className="btn sm"
          disabled={acting.busy}
          onClick={() => void setActive()}
        >
          {webhook.active ? 'Pause' : 'Resume'}
        </button>
        <button
          type="button"
          className="btn sm"
          disabled={acting.busy}
          onClick={() => void rotate()}
        >
          Replace secret
        </button>
        <button type="button" className="btn sm danger" onClick={() => setRemoving(true)}>
          Remove
        </button>
      </div>
      {showDeliveries ? (
        <div id={deliveriesId}>
          <WebhookDeliveries webhookId={webhook.id} />
        </div>
      ) : null}
      {removing ? (
        <ConfirmDialog
          title="Remove this webhook?"
          confirmLabel="Remove"
          busy={acting.busy}
          failure={acting.failure}
          onConfirm={() => void remove()}
          onCancel={() => setRemoving(false)}
        >
          Nothing more is sent to {webhook.url}, and its record of deliveries goes with it.
        </ConfirmDialog>
      ) : null}
    </div>
  );
}

export function WebhooksCard({ workspaceId }: { workspaceId: number }): ReactElement {
  const asked = { params: { id: workspaceId } };
  const { data, error, reload } = useApi(listWebhooks, asked);
  const [url, setUrl] = useState('');
  const [description, setDescription] = useState('');
  const [events, setEvents] = useState<WebhookEvent[]>([]);
  const [secret, setSecret] = useState<string | null>(null);
  const form = useCheckedForm(
    CreateWebhookBody,
    { url, description, events, active: true },
    async (body) => {
      const made = await call(createWebhook, { params: { id: workspaceId }, body });
      setUrl('');
      setDescription('');
      setEvents([]);
      setSecret(made.secret);
      reload();
    },
  );
  return (
    <div className="card" data-testid="webhooks">
      <div className="card-h">
        <WebhookIcon size={16} />
        <h3 className="grow">Webhooks</h3>
      </div>
      <div className="card-b col" style={{ gap: 12 }}>
        <div className="small muted">
          Tell another system (a build, a ticket queue, a chat channel) what happens in this
          workspace. Deliveries carry ids and titles only, never file contents.
        </div>
        <SigningScheme />
        {secret ? (
          <OneTimeSecret
            label="Webhook signing secret"
            value={secret}
            note="Keep this secret where the receiver can use it to check each delivery's signature. It is shown only now."
          />
        ) : null}
      </div>
      {error && !data ? (
        <div className="card-b">
          <ErrorState error={error} onRetry={reload} />
        </div>
      ) : null}
      <div className="list">
        {data?.items.map((webhook) => (
          <WebhookRow key={webhook.id} webhook={webhook} onChanged={reload} onSecret={setSecret} />
        ))}
      </div>
      <form
        className="card-b col"
        style={{ gap: 12, maxWidth: 640 }}
        onSubmit={form.onSubmit}
        noValidate
      >
        <TextField
          label="Address to send to"
          type="url"
          value={url}
          onChange={setUrl}
          error={form.errors.url}
          autoComplete="off"
          hint="An http or https address on a server outside this network."
        />
        <TextField
          label="What it is for"
          value={description}
          onChange={setDescription}
          error={form.errors.description}
          autoComplete="off"
          optional
        />
        <EventChoices chosen={events} onChange={setEvents} />
        {form.errors.events ? <div className="field-error">{form.errors.events}</div> : null}
        <FormFailure failure={form.failure} />
        <div>
          <button type="submit" className="btn primary" disabled={form.busy}>
            {form.busy ? 'Adding…' : 'Add webhook'}
          </button>
        </div>
      </form>
    </div>
  );
}
