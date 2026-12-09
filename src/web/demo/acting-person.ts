/**
 * Who the demo acts as (D9). There are no passwords in the demo: the server acts as the first
 * sample person until the visitor picks another from the top bar, which signs this browser in as
 * them (`POST /demo/sign-in`). This module is loaded only when the server says it runs the demo.
 */
import type { Me } from '../../shared/api/identity';
import type { InstanceInfo } from '../../shared/api/instance';
import { request, setRequestHeader } from '../api/client';
import { isServerBeforeSignIn } from '../identity/instance';

/**
 * A server from before sign-in acts as whoever the `x-user-id` header names, and this browser
 * remembers the choice. Goes with SERVER_BEFORE_SIGN_IN when Platform A2 lands.
 */
const beforeSignIn = {
  storageKey: 'countersign.user',
  header: 'x-user-id',
  /** the analyst who builds the model */
  firstPerson: 'priya',
  stored(): string {
    try {
      return localStorage.getItem(this.storageKey) ?? this.firstPerson;
    } catch {
      // storage can be unavailable (private browsing, blocked cookies); the default still works
      return this.firstPerson;
    }
  },
  actAs(id: string): void {
    setRequestHeader(this.header, id);
    try {
      localStorage.setItem(this.storageKey, id);
    } catch {
      // not remembered across reloads, but this tab still acts as `id`
    }
  },
};

/** The person the demo acts as for this browser now; returns their id. */
export async function startActing(instance: InstanceInfo): Promise<string> {
  if (isServerBeforeSignIn(instance)) {
    const id = beforeSignIn.stored();
    beforeSignIn.actAs(id);
    return id;
  }
  return (await request<Me>('/me')).id;
}

/** Act as sample person `id` from now on. */
export async function actAs(instance: InstanceInfo, id: string): Promise<void> {
  if (isServerBeforeSignIn(instance)) {
    beforeSignIn.actAs(id);
    return;
  }
  await request<Me>('/demo/sign-in', { method: 'POST', body: { userId: id } });
}
