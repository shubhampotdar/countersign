/** The route that tells the web app, before anyone signs in, what kind of installation this is. */
import * as api from '../../shared/api/instance';
import { APP_NAME } from '../../shared/glossary';
import { setupRequired } from '../auth/accounts';
import type { IdentityCore } from '../auth/core';
import { type Route, route } from './route';

export interface InstanceFacts {
  version: string;
  maxUploadBytes: number;
}

export function instanceRoutes(core: IdentityCore, facts: InstanceFacts): Route[] {
  return [
    route(api.getInstance, () => ({
      name: APP_NAME,
      version: facts.version,
      // set by the release build; a server run from source does not know it
      commit: null,
      demo: core.settings.demo,
      setupRequired: setupRequired(core),
      // email arrives with notifications (D18)
      emailEnabled: false,
      maxUploadBytes: facts.maxUploadBytes,
    })),
  ];
}
