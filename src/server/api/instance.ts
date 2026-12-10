/** The route that tells the web app, before anyone signs in, what kind of installation this is. */
import * as api from '../../shared/api/instance';
import { APP_NAME } from '../../shared/glossary';
import { setupRequired } from '../auth/accounts';
import { instanceSettings } from '../auth/admin';
import type { IdentityCore } from '../auth/core';
import { evidenceKey } from '../evidence';
import { openApiDocument } from './openapi';
import { PUBLIC } from './access';
import { type Route, route } from './route';

export interface InstanceFacts {
  version: string;
  maxUploadBytes: number;
}

export function instanceRoutes(core: IdentityCore, facts: InstanceFacts): Route[] {
  // made once: it changes only with the contract
  const document = openApiDocument(facts.version);
  return [
    route(api.getInstance, PUBLIC, () => ({
      name: APP_NAME,
      version: facts.version,
      // set by the release build; a server run from source does not know it
      commit: null,
      demo: core.settings.demo,
      setupRequired: setupRequired(core),
      emailEnabled: core.settings.email ?? false,
      maxUploadBytes: facts.maxUploadBytes,
      workspaceCreation: instanceSettings(core).workspaceCreation,
      evidenceKey: evidenceKey(core.db),
    })),

    route(api.getOpenApi, PUBLIC, () => document),
  ];
}
