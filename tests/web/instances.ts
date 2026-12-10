/** The server's own description and a signed-in person, as the identity endpoints answer. */
import type { Me } from '../../src/shared/api/identity';
import type { InstanceInfo } from '../../src/shared/api/instance';

/** stands for the instance's evidence signing key; nothing here verifies with it */
export const TEST_EVIDENCE_KEY: InstanceInfo['evidenceKey'] = {
  keyId: 'sha256:test',
  publicKey: '-----BEGIN PUBLIC KEY-----\ntest\n-----END PUBLIC KEY-----',
};

export const INSTANCE: InstanceInfo = {
  name: 'Countersign',
  version: '1.0.0',
  commit: null,
  demo: false,
  setupRequired: false,
  emailEnabled: true,
  maxUploadBytes: 50_000_000,
  workspaceCreation: 'anyone',
  evidenceKey: TEST_EVIDENCE_KEY,
};

export const ADA: Me = {
  id: 'ada',
  name: 'Ada Lovelace',
  email: 'ada@example.com',
  title: 'Controller',
  team: 'Finance',
  initials: 'AL',
  color: '#2b55a3',
  role: 'admin',
  createdAt: '2026-12-10T09:30:00.000Z',
};

/** The same server running the demo, signed in as a sample person. */
export const DEMO_INSTANCE: InstanceInfo = { ...INSTANCE, demo: true };
export const PRIYA: Me = { ...ADA, id: 'priya', name: 'Priya Raman', email: null };
