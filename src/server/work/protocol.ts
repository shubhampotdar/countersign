/**
 * What crosses between the request thread and an engine worker. Only plain
 * data survives the crossing (an error arrives without its class or its own
 * fields), so a task's outcome is sent as an envelope: its value, a refusal
 * of the file in words for the person who sent it, or a failure described by
 * its class and stack frames only, since an error's message may quote the
 * file it was reading.
 */
import type { Limits } from '../../engine/common/limits';

/** An error as the log may record it: its class and stack frames, never its message. */
export interface ErrorInfo {
  errorType: string;
  stack: string;
  /** the fields a breach of the contract names (log.ts ContractBreach) */
  fields?: string;
}

/** The codes of the engine's refusals: too large (413) or not readable (400). */
export const REFUSAL_CODES = ['too_large', 'invalid_request'] as const;

/** The engine refused the file, or the work on it: a function of the file and the limits. */
export interface RefusalInfo {
  code: (typeof REFUSAL_CODES)[number];
  message: string;
  /** what failed underneath when the refusal stands in for an unexpected error */
  cause?: ErrorInfo;
}

export type Envelope<T> = (
  { ok: true; value: T } | { ok: false; refusal: RefusalInfo } | { ok: false; failure: ErrorInfo }
) & {
  /** files the task had to parse, not finding them kept: charged to whoever asked (pool.ts) */
  parsed?: number;
  /** searches' worth of folding the task did: charged to whoever asked, as searches (pool.ts) */
  folded?: number;
};

/** What every worker is started with. */
export interface WorkerSettings {
  /** the blob store's folder, which workers read and write too */
  blobDir: string;
  limits: Limits;
  /** parsed files each worker keeps */
  modelCacheBytes: number;
  /** load the demo's tasks (D9) */
  demo: boolean;
}

/** A task as it is posted to a worker. `started` hears when the worker begins it. */
export interface TaskMessage {
  name: string;
  args: unknown;
  started?: MessagePort;
}
