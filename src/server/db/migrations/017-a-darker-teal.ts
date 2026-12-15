/**
 * A person's colour is kept when they are added (auth/people.ts). White
 * initials on the old teal, #0d9488, were 3.74:1, under the 4.5:1 text needs;
 * people given it now have the darker #0f766e (5.47:1). Only that exact value
 * changes: every other colour stays as it was.
 */
import type { Migration } from '../migrate';

export const aDarkerTeal: Migration = {
  version: 17,
  name: 'a darker teal',
  up: `UPDATE users SET color = '#0f766e' WHERE color = '#0d9488';`,
};
