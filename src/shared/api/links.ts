/**
 * The links that carry a one-time token: an invitation and a password reset.
 * The server builds them (API responses, operator commands, email later) and
 * the web app routes their paths, both from these constants, so the two
 * cannot drift apart.
 *
 * The token follows a `#`, so it never reaches a server log or a `Referer`;
 * the page reads it from `location.hash` and sends it in a request body.
 */

/** The web app's page for an invitation link. */
export const INVITATION_PATH = '/invite';

/** The web app's page for a password reset link. */
export const PASSWORD_RESET_PATH = '/reset-password';

/** `base` is where people open the app, as an origin (`https://host[:port]`). */
function link(base: string, path: string, token: string): string {
  return `${base.replace(/\/+$/, '')}${path}#${encodeURIComponent(token)}`;
}

/** The link that accepts an invitation. */
export function invitationLink(base: string, token: string): string {
  return link(base, INVITATION_PATH, token);
}

/** The link that sets a new password. */
export function passwordResetLink(base: string, token: string): string {
  return link(base, PASSWORD_RESET_PATH, token);
}

/** The web app's page for a change request; emails and webhooks link to it. */
export const CHANGE_REQUEST_PATH = '/cr/:id';

/** The link to a change request's page. */
export function changeRequestLink(base: string, id: number): string {
  return `${base.replace(/\/+$/, '')}${CHANGE_REQUEST_PATH.replace(':id', String(id))}`;
}
