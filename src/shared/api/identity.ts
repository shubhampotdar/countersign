/**
 * Identity: the first administrator on a fresh install, signing in and out,
 * the signed-in person, their password, and resetting a forgotten one.
 *
 * Signing in (`setup`, `signIn`, `completePasswordReset`, and accepting an
 * invitation) sets the session cookie and returns `Me`. A password change
 * ends every other session of that person.
 */
import { z } from 'zod';
import { Email, Ok, Password, PersonName, Timestamp, UserId } from './common';
import { endpoint } from './endpoint';

export const InstanceRole = z.enum(['admin', 'member']);
export type InstanceRole = z.infer<typeof InstanceRole>;

/** The signed-in person. */
export const Me = z.object({
  id: UserId,
  name: z.string(),
  /** null for a person without an account: the sample people of the demo */
  email: z.string().nullable(),
  title: z.string(),
  team: z.string(),
  initials: z.string(),
  color: z.string(),
  role: InstanceRole,
  createdAt: Timestamp,
});
export type Me = z.infer<typeof Me>;

export const SetupBody = z.strictObject({ name: PersonName, email: Email, password: Password });
export type SetupBody = z.infer<typeof SetupBody>;

export const SignInBody = z.strictObject({
  email: Email,
  // any length, so a password set before a rule changed can still be typed
  password: z.string().min(1, 'must not be empty').max(1024),
});
export type SignInBody = z.infer<typeof SignInBody>;

export const UpdateProfileBody = z.strictObject({
  name: PersonName.optional(),
  title: z.string().trim().max(100).optional(),
  team: z.string().trim().max(100).optional(),
});
export type UpdateProfileBody = z.infer<typeof UpdateProfileBody>;

export const ChangePasswordBody = z.strictObject({
  currentPassword: z.string().min(1, 'must not be empty').max(1024),
  newPassword: Password,
});
export type ChangePasswordBody = z.infer<typeof ChangePasswordBody>;

export const RequestPasswordResetBody = z.strictObject({ email: Email });
export type RequestPasswordResetBody = z.infer<typeof RequestPasswordResetBody>;

/** A password-reset token, from the link in the email (or the link an administrator passed on). */
export const ResetToken = z.string().min(1).max(200);

export const PasswordResetLookup = z.object({ email: z.string(), expiresAt: Timestamp });
export type PasswordResetLookup = z.infer<typeof PasswordResetLookup>;

export const CompletePasswordResetBody = z.strictObject({ token: ResetToken, password: Password });
export type CompletePasswordResetBody = z.infer<typeof CompletePasswordResetBody>;

/** Create the first administrator. Refused (409) once any account exists. */
export const setup = endpoint({
  method: 'POST',
  path: '/auth/setup',
  summary: 'Create the first administrator on a fresh install, and sign in as them',
  access: 'public',
  body: SetupBody,
  response: Me,
});

export const signIn = endpoint({
  method: 'POST',
  path: '/auth/sign-in',
  summary: 'Sign in with an email address and password',
  access: 'public',
  body: SignInBody,
  response: Me,
});

/** Ends the current session. Succeeds when already signed out. */
export const signOut = endpoint({
  method: 'POST',
  path: '/auth/sign-out',
  summary: 'Sign out of this browser',
  access: 'public',
  response: Ok,
});

/** 401 when nobody is signed in: the web app's way to ask. */
export const getMe = endpoint({
  method: 'GET',
  path: '/me',
  summary: 'The signed-in person',
  access: 'user',
  response: Me,
});

export const updateProfile = endpoint({
  method: 'PATCH',
  path: '/me',
  summary: 'Change your name, title or team',
  access: 'session',
  body: UpdateProfileBody,
  response: Me,
});

/** Ends every other session of this person; this one stays signed in. */
export const changePassword = endpoint({
  method: 'POST',
  path: '/me/password',
  summary: 'Change your password',
  access: 'session',
  body: ChangePasswordBody,
  response: Ok,
});

/**
 * Emails a reset link when the address has an account. The reply is the same
 * whether or not it does, so it cannot be used to find accounts. Without
 * email (`emailEnabled` false in the instance information) this is refused
 * with 409 and an administrator makes the link instead.
 */
export const requestPasswordReset = endpoint({
  method: 'POST',
  path: '/auth/password-reset',
  summary: 'Email a password-reset link',
  access: 'public',
  body: RequestPasswordResetBody,
  response: Ok,
});

/** Whose password a reset token is for; 404 when the token is unknown, used or expired. */
export const lookUpPasswordReset = endpoint({
  method: 'POST',
  path: '/auth/password-reset/lookup',
  summary: 'Check a password-reset token',
  access: 'public',
  body: z.strictObject({ token: ResetToken }),
  response: PasswordResetLookup,
});

/** Sets the new password, ends every session of that person, and signs in. */
export const completePasswordReset = endpoint({
  method: 'POST',
  path: '/auth/password-reset/complete',
  summary: 'Set a new password with a reset token, and sign in',
  access: 'public',
  body: CompletePasswordResetBody,
  response: Me,
});
