/**
 * The API contract. Each group of endpoints is a namespace
 * (`identity.signIn`); the building blocks every group shares are exported
 * as they are. README.md explains the conventions.
 */
export * from './common';
export * from './endpoint';
export * from './issues';
export * from './bounds';
export * as admin from './admin';
export * as changeRequests from './change-requests';
export * as checks from './checks';
export * as demo from './demo';
export * as drafts from './drafts';
export * as engine from './engine';
export * as evidence from './evidence';
export * as files from './files';
export * as idempotency from './idempotency';
export * as identity from './identity';
export * as instance from './instance';
export * as invitations from './invitations';
export * as links from './links';
export * as members from './members';
export * as notifications from './notifications';
export * as records from './records';
export * as sessions from './sessions';
export * as tokens from './tokens';
export * as versions from './versions';
export * as webhooks from './webhooks';
export * as workspaces from './workspaces';
