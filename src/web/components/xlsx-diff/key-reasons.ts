/**
 * Why a column chosen to match a sheet's rows was not used, in the pages' words: the reasons are
 * the engine's own list, so a reason it adds cannot go unsaid here (it would not compile).
 */
import { KEY_NOT_USED_REASONS, type KeyNotUsedReason } from '../../../engine/browser';

/** Read after "…was chosen to match rows, but ", before ", so it was not used." */
export const WHY_NOT_USED: Record<KeyNotUsedReason, string> = {
  repeats: 'a value is in it twice',
  empty: 'some rows have nothing in it',
  missing: 'one of the versions has nothing in it',
  unmatched: 'no value in it is in both versions',
  numbering: 'it numbers the rows, so it says where a row stands, not which record it is',
  formulas: 'its cells are formulas, so its values follow other cells',
};

export function isKeyNotUsedReason(value: unknown): value is KeyNotUsedReason {
  return (KEY_NOT_USED_REASONS as readonly unknown[]).includes(value);
}
