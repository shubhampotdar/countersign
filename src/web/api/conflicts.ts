/**
 * What a page does with each 409 the contract has. Every page that can be refused with one names
 * a way out for every `ConflictReason`, as a typed plan: a reason added to the contract fails the
 * type check on each page until someone decides what that page does with it. A reason the page
 * does not expect still gets a way out, so no button is left that would only be refused again.
 */
import type { ConflictReason } from '../../shared/api/common';
import { conflictReason, type ApiError } from './client';

export type ConflictPlan<Way extends string> = Readonly<Record<ConflictReason, Way>>;

/** The page's way out for this refusal; null when it is not a 409. */
export function wayOut<Way extends string>(plan: ConflictPlan<Way>, error: ApiError): Way | null {
  if (error.status !== 409) return null;
  // a 409 without a reason the contract knows is treated as `other`
  return plan[conflictReason(error) ?? 'other'];
}
