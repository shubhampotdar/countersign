/**
 * Webhooks, for a workspace's owners (`administer`): where to tell another system what happens
 * here. Adding one or replacing its secret shows the secret once, with how deliveries are signed
 * so the receiver can check them. Each webhook can be paused, tested, removed, and its deliveries
 * read and sent again. One the server turned off after a long run of failures says so, with why,
 * and is turned on again from its row.
 */
import { useId, useState, type ReactElement } from 'react';
import { useFocusAfterRemoval } from '../../../components/useFocusAfterRemoval';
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
import {
  DROPPED_WHY,
  EVENT_WORDS,
  OFF_WORDS,
  STATUS_TONE,
  STATUS_WORDS,
  droppedWords,
  refusedAsStale,
} from './webhook-words';
import { BusyButton } from '../../../components/BusyButton';

/** How a receiver checks a delivery came from here: the scheme in the contract's own words. */
function SigningScheme(): ReactElement {
  return (
    <details className="small">
      <summary>How deliveries are signed</summary>
      <div className="col mt-sm" style={{ gap: 4 }}>
        <div>
          Each delivery is a POST of JSON. The header <code>X-Countersign-Signature</code> holds{' '}
          <code>sha256=</code> and the hex HMAC-SHA256, under the secret, of{' '}
          <code>X-Countersign-Timestamp</code> (Unix seconds), a full stop and the exact body bytes:
          compute it the same way and compare before trusting the body, and refuse a timestamp more
          than 5 minutes old.
        </div>
        <div>
          <code>X-Countersign-Event</code> names the event and <code>X-Countersign-Delivery</code>{' '}
          the delivery (a delivery sent again has a new one); a delivery may arrive twice, so drop
          an id already seen. A 2xx answer within 10 seconds counts as delivered; redirects are not
          followed. A failed delivery is tried again after 1, 5 and 30 minutes, then 2 and 6 hours.
        </div>
      </div>
    </details>
  );
}

/** A secret just made, and the webhook it signs for. */
interface NewSecret {
  webhook: Pick<Webhook, 'id' | 'url'>;
  secret: string;
}

function EventChoices({
  chosen,
  onChange,
  error,
}: {
  chosen: readonly WebhookEvent[];
  onChange: (events: WebhookEvent[]) => void;
  error: string | undefined;
}): ReactElement {
  const errorId = useId();
  const toggle = (event: WebhookEvent): void =>
    onChange(chosen.includes(event) ? chosen.filter((e) => e !== event) : [...chosen, event]);
  return (
    <fieldset className="webhook-events" aria-describedby={error ? errorId : undefined}>
      <legend className="small bold">Send when</legend>
      {WebhookEvent.options.map((event) => (
        <label key={event} className="row small" style={{ gap: 6 }}>
          <input type="checkbox" checked={chosen.includes(event)} onChange={() => toggle(event)} />
          {EVENT_WORDS[event]}
        </label>
      ))}
      {error ? (
        <div className="field-error" id={errorId}>
          {error}
        </div>
      ) : null}
    </fieldset>
  );
}

/** The webhook's state in a word or two: sending, paused by an owner, or turned off by the server. */
function stateWords(webhook: Webhook): string {
  if (webhook.active) return 'active';
  return webhook.disabledAt ? 'turned off after failing' : 'paused';
}

function activeLabel(webhook: Webhook): string {
  if (webhook.active) return 'Pause';
  return webhook.disabledAt ? 'Turn on again' : 'Resume';
}

function WebhookRow({
  webhook,
  onChanged,
  onSecret,
  onRemoved,
}: {
  webhook: Webhook;
  onChanged: () => void;
  onSecret: (made: NewSecret) => void;
  onRemoved: () => void;
}): ReactElement {
  const toast = useToast();
  const acting = useAction();
  const [showDeliveries, setShowDeliveries] = useState(false);
  const [removing, setRemoving] = useState(false);
  const [replacing, setReplacing] = useState(false);
  // each test sent: the deliveries shown load again
  const [sent, setSent] = useState(0);
  const deliveriesId = useId();
  const offId = useId();
  // a webhook that is off sends nothing, so it offers no test and no redelivery, and says why
  const offReasonId = webhook.active ? undefined : offId;
  // turned off since the page loaded: the server's words, as a toast, and the row as it is now
  const act = (work: () => Promise<void>): Promise<boolean> =>
    acting.run(work, (error) => {
      if (!refusedAsStale(error)) return false;
      toast('error', error.message);
      onChanged();
      return true;
    });
  const setActive = (): Promise<boolean> =>
    act(async () => {
      await call(updateWebhook, {
        params: { id: webhook.id },
        // refused if the webhook changed since it was shown
        body: { active: !webhook.active, revision: webhook.revision },
      });
      toast('ok', webhook.active ? 'Webhook paused' : 'Webhook turned on');
      onChanged();
    });
  const ping = (): Promise<boolean> =>
    act(async () => {
      await call(pingWebhook, { params: { id: webhook.id } });
      toast('ok', 'Test delivery queued');
      setShowDeliveries(true);
      setSent((n) => n + 1);
    });
  const rotate = (): Promise<boolean> =>
    act(async () => {
      // refused if the webhook changed since it was shown
      const replaced = await call(rotateWebhookSecret, {
        params: { id: webhook.id },
        body: { revision: webhook.revision },
      });
      setReplacing(false);
      onSecret({ webhook, secret: replaced.secret });
      // the replacement moved the revision on: the next change must name the new one
      onChanged();
    });
  const remove = (): Promise<boolean> =>
    act(async () => {
      await call(deleteWebhook, { params: { id: webhook.id } });
      toast('ok', 'Webhook removed');
      setRemoving(false);
      onRemoved();
    });
  return (
    <div className="list-item col" style={{ alignItems: 'stretch' }} data-testid="webhook">
      <div className="row" style={{ flexWrap: 'wrap', gap: 8 }}>
        <div className="grow" style={{ minWidth: 0 }}>
          <div className="bold mono ellipsis">{webhook.url}</div>
          <div className="small muted">
            {webhook.description ? `${webhook.description} · ` : ''}
            {webhook.events.length} {webhook.events.length === 1 ? 'event' : 'events'} ·{' '}
            {stateWords(webhook)}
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
        <BusyButton
          type="button"
          className="btn sm"
          busy={acting.busy}
          failed={acting.failed}
          disabled={!webhook.active}
          aria-describedby={offReasonId}
          onClick={() => void ping()}
        >
          Send a test
        </BusyButton>
        <BusyButton
          type="button"
          className="btn sm"
          busy={acting.busy}
          failed={acting.failed}
          onClick={() => void setActive()}
        >
          {activeLabel(webhook)}
        </BusyButton>
        <BusyButton
          type="button"
          className="btn sm"
          busy={acting.busy}
          failed={acting.failed}
          onClick={() => setReplacing(true)}
        >
          Replace secret
        </BusyButton>
        <button type="button" className="btn sm danger" onClick={() => setRemoving(true)}>
          Remove
        </button>
      </div>
      {webhook.active ? null : (
        <div className="small muted" id={offId}>
          {OFF_WORDS}
        </div>
      )}
      {webhook.droppedCount > 0 ? (
        <div className="banner warn small" data-testid="webhook-dropped">
          {/* one sentence in one element: a banner spaces its children apart */}
          <span>
            {droppedWords(webhook)}
            {webhook.droppedSince ? (
              <>
                , the first <Time iso={webhook.droppedSince} />
              </>
            ) : null}
            , {DROPPED_WHY}. The count starts again once a delivery gets through with none waiting.
          </span>
        </div>
      ) : null}
      {webhook.disabledAt ? (
        <div className="banner warn small" data-testid="webhook-turned-off">
          <span>
            <b>Turned off by the server</b> <Time iso={webhook.disabledAt} />
            {webhook.disabledReason ? <>: {webhook.disabledReason}</> : '.'} Nothing is sent until
            it is turned on again. Check the receiver is ready, turn it on again, then use “Send a
            test” to see it answer.
          </span>
        </div>
      ) : null}
      {showDeliveries ? (
        <div id={deliveriesId}>
          <WebhookDeliveries
            webhookId={webhook.id}
            sent={sent}
            offReasonId={offReasonId}
            onRefusedAsOff={onChanged}
          />
        </div>
      ) : null}
      {replacing ? (
        <ConfirmDialog
          title="Replace this webhook's secret?"
          confirmLabel="Replace secret"
          busy={acting.busy}
          failed={acting.failed}
          failure={acting.failure}
          onConfirm={() => void rotate()}
          onCancel={() => setReplacing(false)}
        >
          The old secret stops working at once: deliveries to {webhook.url} are signed with the new
          one, so the receiver fails to check them until it has it.
        </ConfirmDialog>
      ) : null}
      {removing ? (
        <ConfirmDialog
          title="Remove this webhook?"
          confirmLabel="Remove"
          busy={acting.busy}
          failed={acting.failed}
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
  const [secret, setSecret] = useState<NewSecret | null>(null);
  const { headingRef, removed } = useFocusAfterRemoval<HTMLHeadingElement>();
  const forget = (id: number): void => {
    // a removed webhook's secret is of no use: its banner goes with it
    setSecret((shown) => (shown?.webhook.id === id ? null : shown));
    removed();
    reload();
  };
  const form = useCheckedForm(
    CreateWebhookBody,
    { url, description, events, active: true },
    async (body) => {
      const made = await call(createWebhook, { params: { id: workspaceId }, body });
      setUrl('');
      setDescription('');
      setEvents([]);
      setSecret({ webhook: made.webhook, secret: made.secret });
      reload();
    },
  );
  return (
    <div className="card" data-testid="webhooks">
      <div className="card-h">
        <WebhookIcon size={16} />
        <h3 className="grow" ref={headingRef} tabIndex={-1}>
          Webhooks
        </h3>
      </div>
      <div className="card-b col" style={{ gap: 12 }}>
        <div className="small muted">
          Tell another system (a build, a ticket queue, a chat channel) what happens in this
          workspace. Deliveries carry ids and titles only, never file contents.
        </div>
        <SigningScheme />
        {/* announced when it appears, so a screen reader hears the new secret is there */}
        <output aria-label="New signing secret">
          {secret ? (
            <OneTimeSecret
              label="Webhook signing secret"
              value={secret.secret}
              note={`The signing secret for ${secret.webhook.url}. Keep it where the receiver can use it to check each delivery's signature. It is shown only now.`}
            />
          ) : null}
        </output>
      </div>
      {error && !data ? (
        <div className="card-b">
          <ErrorState error={error} onRetry={reload} />
        </div>
      ) : null}
      <div className="list">
        {data?.items.map((webhook) => (
          <WebhookRow
            key={webhook.id}
            webhook={webhook}
            onChanged={reload}
            onSecret={setSecret}
            onRemoved={() => forget(webhook.id)}
          />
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
        <EventChoices chosen={events} onChange={setEvents} error={form.errors.events} />
        <FormFailure failure={form.failure} />
        <div>
          <BusyButton type="submit" className="btn primary" busy={form.busy} failed={form.failed}>
            {form.busy ? 'Adding…' : 'Add webhook'}
          </BusyButton>
        </div>
      </form>
    </div>
  );
}
