/**
 * The demo's database (D9): marked as the demo's for life, with the stamp key
 * every seeded demo shares, so the committed sample files verify against it.
 * A real instance has neither: demo mode refuses it, and its stamp key is its
 * own, made at random on first use.
 */
import type { Db } from '../db';

/** Not a secret: the demo's data is public, and so is the key its sample files are stamped with. */
export const DEMO_STAMP_KEY = 'Y291bnRlcnNpZ24gZGVtbyBzdGFtcHMsIG5vdCBhIHNlY3JldA==';

/** Make a new, empty database the demo's: the mark and the demo's stamp key, together. */
export function makeDemoDatabase(db: Db): void {
  db.tx(() => {
    db.instance.markDemo();
    db.instanceKeys.preset('stamp-hmac', DEMO_STAMP_KEY);
  });
}
