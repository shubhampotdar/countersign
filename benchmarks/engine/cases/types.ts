/**
 * One measured operation for the bar: the costliest accepted input found for
 * an engine operation, and the operation itself. The bar command (`bar.ts`)
 * calls `prepare` in a process of its own; when it returns files (a buffer,
 * or an object of buffers) they are handed over on disk, so building them
 * leaves no freed memory for the operation to reuse. A fresh process then
 * reads them, calls `load` if there is one (parsing, say), and measures the
 * time `run` takes and how far it grows the resident set. Neither
 * `prepare` nor `load` is measured. No case may take more than 30 s or
 * grow memory by more than 1.5 GB.
 */
export interface OperationCase<T = unknown, U = T> {
  /** The operation measured, e.g. "diffDocs", "three-way merge", "recalcXlsx". */
  operation: string;
  /** One line on the input: what it holds and why it is the costliest found. */
  what: string;
  /** Builds the input (files, parsed models). Not measured. */
  prepare(): Promise<T>;
  /** Turns what `prepare` made into what `run` takes, as the server would hold it (parsed models, say). Not measured. */
  load?(prepared: T): Promise<U>;
  /** The operation on the input; its result is returned so it is not optimised away. */
  run(input: U): Promise<unknown> | unknown;
}

/** A case whose input type is its own business: `prepare`'s result goes to `run` unchanged. */
export function operationCase<T, U = T>(spec: OperationCase<T, U>): OperationCase {
  return spec as unknown as OperationCase;
}

export type OperationCases = Record<string, OperationCase>;
