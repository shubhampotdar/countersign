/** Facts about the server the app needs before anyone signs in. */
import type { InstanceInfo } from '../../shared/api/instance';
import { ApiError, request } from '../api/client';

/**
 * A server from before sign-in (Platform A1) has no /instance and acts as whoever the
 * `x-user-id` header names, which is the demo's way. Remove this, and its use in
 * demo/acting-person.ts, once every server has sign-in (Platform A2).
 */
const SERVER_BEFORE_SIGN_IN: InstanceInfo = {
  name: 'Countersign',
  version: '0.0.0',
  commit: null,
  demo: true,
  setupRequired: false,
  emailEnabled: false,
  maxUploadBytes: 50 * 1024 * 1024,
};

export function isServerBeforeSignIn(instance: InstanceInfo): boolean {
  return instance === SERVER_BEFORE_SIGN_IN;
}

export async function loadInstance(): Promise<InstanceInfo> {
  try {
    return await request<InstanceInfo>('/instance');
  } catch (e) {
    if (e instanceof ApiError && e.status === 404) return SERVER_BEFORE_SIGN_IN;
    throw e;
  }
}
