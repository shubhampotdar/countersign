/** Every migration, in order. Add one by adding a file and listing it here. */
import type { Migration } from '../migrate';
import { initial } from './001-initial';
import { identity } from './002-identity';
import { instanceKeys } from './003-instance-keys';
import { audit } from './004-audit';
import { indexes } from './005-indexes';
import { workingTogether } from './006-working-together';
import { whatWritingLost } from './007-what-writing-lost';
import { webhookLimits } from './008-webhook-limits';
import { webhookTurns } from './009-webhook-turns';
import { oneOpenRequest } from './010-one-open-request';
import { whatWasShown } from './011-what-was-shown';
import { claimsNameTheirStart } from './012-claims-name-their-start';
import { oneServer } from './013-one-server';
import { answersNameTheirWorkspace } from './014-answers-name-their-workspace';
import { theLockCountsBeats } from './015-the-lock-counts-beats';
import { whatAMergeDidNotCarry } from './016-what-a-merge-did-not-carry';
import { aDarkerTeal } from './017-a-darker-teal';
import { decisionsByConflict } from './018-decisions-by-conflict';
import { decidersAsTheyWere } from './019-deciders-as-they-were';
import { combineWords } from './020-combine-words';
import { rowKeys } from './021-row-keys';
import { mergeRowKeys } from './022-merge-row-keys';
import { mergeRowMatching } from './023-merge-row-matching';
import { whoMadeWhat } from './024-who-made-what';
import { reviewRowKeys } from './025-review-row-keys';

export const MIGRATIONS: readonly Migration[] = [
  initial,
  identity,
  instanceKeys,
  audit,
  indexes,
  workingTogether,
  whatWritingLost,
  webhookLimits,
  webhookTurns,
  oneOpenRequest,
  whatWasShown,
  claimsNameTheirStart,
  oneServer,
  answersNameTheirWorkspace,
  theLockCountsBeats,
  whatAMergeDidNotCarry,
  aDarkerTeal,
  decisionsByConflict,
  decidersAsTheyWere,
  combineWords,
  rowKeys,
  mergeRowKeys,
  mergeRowMatching,
  whoMadeWhat,
  reviewRowKeys,
];
