/** Each audit action in words, as the log lists it. */
import type { AuditAction } from '../../../shared/api/admin';

export const AUDIT_WORDS: Record<AuditAction, string> = {
  setup: 'Instance set up',
  'sign-in': 'Signed in',
  'sign-in-failed': 'Sign-in failed',
  'account-created': 'Account made',
  'role-changed': 'Instance role changed',
  'password-changed': 'Password changed',
  'password-reset-link': 'Password reset link made',
  'password-reset': 'Password reset',
  'access-ended': 'Access ended',
  'token-created': 'API token made',
  'token-revoked': 'API token revoked',
  'invitation-created': 'Invitation sent',
  'invitation-revoked': 'Invitation withdrawn',
  'invitation-accepted': 'Invitation accepted',
  'workspace-created': 'Workspace created',
  'workspace-settings-changed': 'Workspace settings changed',
  'member-role-changed': 'Member role changed',
  'member-removed': 'Member removed',
  'workspace-claimed': 'Workspace claimed by an administrator',
  merged: 'Change request merged',
  'version-locked': 'Version locked',
  'instance-settings-changed': 'Instance settings changed',
  'audit-exported': 'Audit log exported',
};
