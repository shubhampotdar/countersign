/**
 * Who the server should act as. There is no sign-in yet: the person picked in the top bar is sent
 * as the `x-user-id` header and remembered in this browser. Sign-in replaces this module with a
 * session cookie, which the browser sends by itself.
 */

const USER_STORAGE_KEY = 'countersign.user';
/** Who the demo acts as until someone else is chosen: the analyst who builds the model. */
const DEFAULT_USER = 'priya';

function readStoredUser(): string {
  try {
    return localStorage.getItem(USER_STORAGE_KEY) ?? DEFAULT_USER;
  } catch {
    // storage can be unavailable (private browsing, blocked cookies); the default still works
    return DEFAULT_USER;
  }
}

let actingUser = readStoredUser();

export function getActingUser(): string {
  return actingUser;
}

export function setActingUser(id: string): void {
  actingUser = id;
  try {
    localStorage.setItem(USER_STORAGE_KEY, id);
  } catch {
    // not remembered across reloads, but this session still acts as `id`
  }
}

/** Headers that say who is making a request. */
export function identityHeaders(): Record<string, string> {
  return { 'x-user-id': actingUser };
}
