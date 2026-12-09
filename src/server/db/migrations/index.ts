/** Every migration, in order. Add one by adding a file and listing it here. */
import type { Migration } from '../migrate';
import { initial } from './001-initial';

export const MIGRATIONS: readonly Migration[] = [initial];
