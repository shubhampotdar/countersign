/**
 * Facts about this installation that the web app needs before anyone signs
 * in: which version runs, whether it still needs its first administrator,
 * whether it is the demo, whether it can send email, and who may create a
 * workspace.
 */
import { z } from 'zod';
import { endpoint } from './endpoint';

export const InstanceInfo = z.object({
  name: z.string(),
  /** semantic version of the running server */
  version: z.string(),
  /** the commit it was built from; null when built outside a Git checkout */
  commit: z.string().nullable(),
  /** the sample data, sign-in as a sample person and no administration (COUNTERSIGN_DEMO) */
  demo: z.boolean(),
  /** a fresh install: the setup page must create the first administrator */
  setupRequired: z.boolean(),
  /** the instance can send email: invitations and password resets go by email */
  emailEnabled: z.boolean(),
  /** the largest file an upload may be */
  maxUploadBytes: z.number().int().positive(),
  /** who may create a workspace: anyone signed in, or administrators only (admin.ts) */
  workspaceCreation: z.enum(['anyone', 'admins']),
  /** the public key that signs this instance's evidence packs (D17), to check them against */
  evidenceKey: z.object({ keyId: z.string(), publicKey: z.string() }),
});
export type InstanceInfo = z.infer<typeof InstanceInfo>;

export const getInstance = endpoint({
  method: 'GET',
  path: '/instance',
  summary: 'Version and setup state of this installation',
  access: 'public',
  response: InstanceInfo,
});

/** An OpenAPI 3.1 document: its parts are described by the OpenAPI specification. */
export const OpenApiDocument = z.looseObject({
  openapi: z.literal('3.1.0'),
  info: z.looseObject({ title: z.string(), version: z.string() }),
  paths: z.record(z.string(), z.record(z.string(), z.unknown())),
});
export type OpenApiDocument = z.infer<typeof OpenApiDocument>;

export const getOpenApi = endpoint({
  method: 'GET',
  path: '/openapi.json',
  summary: 'This API described as an OpenAPI 3.1 document, generated from its contract',
  access: 'public',
  response: OpenApiDocument,
});
