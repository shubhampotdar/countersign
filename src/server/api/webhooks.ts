/**
 * Routes for a workspace's webhooks and their deliveries (D19). Owners only
 * (`administer`), and only from a signed-in browser: the endpoints say
 * `access: 'session'`, so an API token is refused. Changes are audited. Not
 * mounted in the demo. Pings and redeliveries are limited per person, each
 * being a request to another system.
 */
import * as api from '../../shared/api/webhooks';
import { RateLimit } from '../auth/rate-limit';
import type { WebhookControl } from '../background';
import type { WebhookRow } from '../db/tables/webhooks';
import type { Workflow } from '../workflow';
import {
  createWebhook,
  deliveryDetail,
  deliveryView,
  ping,
  redeliver,
  replaceSecret,
  updateWebhook,
  webhookView,
} from '../webhooks/manage';
import { deliveryAt, inWorkspace, webhookAt, workspaceAt } from './access';
import { FIRST_DESCENDING, keyFrom, mapPage, pageOf } from './pages';
import { OK, type Route, route } from './route';
import { withUsers } from './views';

/** A webhook as the audit log names it. */
const target = (row: Pick<WebhookRow, 'id' | 'url'>) => ({
  type: 'webhook' as const,
  id: row.id,
  label: row.url,
});

export function webhookRoutes(wf: Workflow, control: WebhookControl): Route[] {
  const { db } = wf;
  // one per server, as the routes are
  const sends = new RateLimit(
    api.SENDS_PER_PERSON.max,
    api.SENDS_PER_PERSON.minutes * 60_000,
    'Too many test deliveries and redeliveries',
  );

  return [
    route(api.listWebhooks, inWorkspace('administer', workspaceAt()), ({ params }) =>
      withUsers({ db }, params.id, {
        items: db.webhooks.ofWorkspace(params.id).map((row) => webhookView(db, row)),
      }),
    ),

    route(
      api.createWebhook,
      inWorkspace('administer', workspaceAt()),
      async (ctx) => {
        // on the audit log in the transaction that makes it
        ctx.onCommit((made: api.WebhookWithSecret) => {
          ctx.audit({
            action: 'webhook-created',
            target: target(made.webhook),
            workspaceId: ctx.params.id,
            detail: { events: made.webhook.events.join(', ') },
          });
          return made;
        });
        await createWebhook(db, control, ctx.params.id, ctx.body, ctx.actor());
        return ctx.committed();
      },
      { writes: 'settles' },
    ),

    route(
      api.updateWebhook,
      inWorkspace('administer', webhookAt()),
      async (ctx) => {
        ctx.onCommit((changed: api.Webhook) => {
          ctx.audit({
            action: 'webhook-changed',
            target: target(changed),
            workspaceId: changed.workspaceId,
            detail: {
              fields: Object.keys(ctx.body)
                .filter((field) => field !== 'revision')
                .join(', '),
            },
          });
          return changed;
        });
        await updateWebhook(db, control, ctx.params.id, ctx.body);
        return ctx.committed();
      },
      { writes: 'settles' },
    ),

    route(api.deleteWebhook, inWorkspace('administer', webhookAt()), (ctx) => {
      const row = db.webhooks.get(ctx.params.id);
      db.webhooks.delete(ctx.params.id);
      if (row)
        ctx.audit({ action: 'webhook-deleted', target: target(row), workspaceId: row.workspaceId });
      return OK;
    }),

    route(api.rotateWebhookSecret, inWorkspace('administer', webhookAt()), (ctx) => {
      const replaced = replaceSecret(db, ctx.params.id, ctx.body.revision);
      ctx.audit({
        action: 'webhook-secret-replaced',
        target: target(replaced.webhook),
        workspaceId: replaced.webhook.workspaceId,
      });
      return replaced;
    }),

    route(api.pingWebhook, inWorkspace('administer', webhookAt()), ({ params, actor }) => {
      sends.take(actor());
      return ping(db, control, params.id, actor());
    }),

    route(api.listWebhookDeliveries, inWorkspace('administer', webhookAt()), ({ params, query }) =>
      mapPage(
        pageOf(
          db.deliveries.page(params.id, keyFrom(query.cursor, FIRST_DESCENDING), query.limit + 1),
          query.limit,
          (d) => d.id,
        ),
        deliveryView,
      ),
    ),

    route(api.getWebhookDelivery, inWorkspace('administer', deliveryAt()), ({ params }) => {
      const row = db.deliveries.get(params.id);
      // the guard found it, so it is there
      if (!row) throw new Error('A delivery the guard found is gone');
      return deliveryDetail(row);
    }),

    route(
      api.redeliverWebhookDelivery,
      inWorkspace('administer', deliveryAt()),
      ({ params, actor }) => {
        sends.take(actor());
        return redeliver(db, control, params.id);
      },
    ),
  ];
}
