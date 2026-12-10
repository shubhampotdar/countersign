/**
 * Who the demo acts as (D9). There are no passwords in the demo: the server acts as the first
 * sample person until the visitor picks another from the top bar, which signs this browser in as
 * them (`POST /demo/sign-in`). This module is loaded only when the server says it runs the demo.
 */
import { demoSignIn } from '../../shared/api/demo';
import { getMe } from '../../shared/api/identity';
import { call } from '../api/call';

/** The sample person the demo acts as for this browser now; returns their id. */
export async function startActing(): Promise<string> {
  return (await call(getMe)).id;
}

/** Act as sample person `id` from now on. */
export async function actAs(id: string): Promise<void> {
  await call(demoSignIn, { body: { userId: id } });
}
