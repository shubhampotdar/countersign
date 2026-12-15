/**
 * What became of a write sent with an `Idempotency-Key` (common.ts), for a
 * client whose answer was lost: ask here first, and send the write again only
 * when the answer is `none` (docs/api.md, "Asking again").
 */
import { z } from 'zod';
import { IDEMPOTENCY_KEY, IDEMPOTENCY_KEY_SHAPE } from './common';
import { endpoint } from './endpoint';

export const KeyParam = z.object({
  /** the key as sent in the header, encoded for a path (`encodeURIComponent`) */
  key: z
    .string()
    .regex(
      IDEMPOTENCY_KEY_SHAPE,
      `must be ${IDEMPOTENCY_KEY.min} to ${IDEMPOTENCY_KEY.max} characters, without spaces`,
    ),
});

export const KeyOutcome = z.discriminatedUnion('state', [
  /**
   * the write was made: its answer, as asking again with the key would give
   * it, while the asker may still open the workspace it was made in; after
   * that (removed from it, or it was deleted) only that it was made
   */
  z.object({
    state: z.literal('done'),
    /** the HTTP status of the kept answer */
    status: z.number().int(),
    /** the kept answer's JSON, the route's own response; null when `canOpen` is false */
    body: z.unknown(),
    /** whether the asker may still open what the write made */
    canOpen: z.boolean(),
  }),
  /** the first request with this key is still being worked on: ask again in a moment */
  z.object({ state: z.literal('running') }),
  /**
   * no write under this key is known. For a key first sent less than
   * `IDEMPOTENCY_HOURS` ago that means nothing has been written under it so far:
   * it was refused or failed, cut short by a restart, or has not reached the
   * server, and sending the write again with it is safe (it is then made once).
   * Past that time the server cannot tell: a kept answer is gone, and the key
   * answers as one never sent, or another person's, does.
   */
  z.object({ state: z.literal('none') }),
]);
export type KeyOutcome = z.infer<typeof KeyOutcome>;

export const getKeyOutcome = endpoint({
  method: 'GET',
  path: '/idempotency/:key',
  summary: 'What became of a write sent with one of your Idempotency-Keys',
  access: 'user',
  params: KeyParam,
  response: KeyOutcome,
});
