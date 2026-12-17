/**
 * What every engine task works with inside a worker: the blob store (read and
 * written directly, so file bytes never cross to the request thread), the
 * limits on what a file may contain (D14), and this worker's cache of parsed
 * files and merges, bounded by bytes (D13). Everything here is keyed by
 * content hash, so an entry can never go stale.
 */
import { readFile } from 'node:fs/promises';
import {
  type AnyModel,
  buildDiffContext,
  type DiffContext,
  diffWorkbooks,
  type EngineMergeResult,
  engineFor,
  EngineLimitError,
  type FileKind,
  InvalidEditError,
  InvalidFileError,
  type Limits,
  type ModelOf,
  type Resolutions,
  type WorkbookDiff,
  type WorkbookModel,
} from '../../../engine';
import type { DiskBlobStore } from '../../blobs/disk-blob-store';
import { errorInfo } from '../../log';
import { ByteLru } from '../lru';
import { readModelRef } from '../model-ref';
import { markNotRecalculated } from '../../../engine/xlsx/recalc';
import type { RefusalInfo } from '../protocol';

/** The three versions and the decisions of a three-way merge. */
export interface MergeKey {
  kind: FileKind;
  base: string;
  main: string;
  head: string;
  resolutions: Resolutions;
  /**
   * documents only: `false` when the workspace asks about two edits to different sentences of one
   * paragraph instead of combining them. Absent when combined (the engine's default), so every
   * key made before the choice existed still names the same merge
   */
  combineWords?: false;
}

/** A workbook model: a stored file, or the result of a merge not yet written. */
export type ModelRef = { blob: string } | { merge: MergeKey };

/** A cache keyed by object identity on both sides: `(a, b) -> value`. */
class PairCache<V> {
  private readonly byFirst = new WeakMap<object, WeakMap<object, V>>();

  getOrCompute(a: object, b: object, compute: () => V): V {
    let inner = this.byFirst.get(a);
    if (!inner) {
      inner = new WeakMap();
      this.byFirst.set(a, inner);
    }
    let value = inner.get(b);
    if (value === undefined) {
      value = compute();
      inner.set(b, value);
    }
    return value;
  }
}

export class ModelStore {
  private readonly cache: ByteLru<unknown>;
  /** files parsed so far, each a cache miss: what a task cost beyond what was kept (pool.ts) */
  parses = 0;
  private readonly contexts = new PairCache<DiffContext>();
  private readonly diffs = new PairCache<WorkbookDiff>();

  constructor(
    private readonly blobs: DiskBlobStore,
    private readonly limits: Limits,
    budget: number,
  ) {
    this.cache = new ByteLru(budget);
  }

  /**
   * The parsed model of a stored file, as `ref` names it (model-ref.ts): with
   * the cells the app wrote without recalculating marked on a workbook.
   */
  model<K extends FileKind>(kind: K, ref: string): Promise<ModelOf<K>> {
    const { blob, notRecalculated } = readModelRef(ref);
    if (!notRecalculated.length || kind !== 'xlsx')
      return this.memo(`model:${kind}:${blob}`, async () => {
        this.parses++;
        return engineFor(kind).parse(await this.blobs.get(blob), { limits: this.limits });
      });
    return this.memo(
      `model:${kind}:${ref}`,
      async () =>
        markNotRecalculated(await this.model('xlsx', blob), notRecalculated) as ModelOf<K>,
    );
  }

  /** Parse a file not stored yet, keeping its model under the hash it will be stored by. */
  staged<K extends FileKind>(kind: K, path: string, sha256: string): Promise<ModelOf<K>> {
    return this.memo(`model:${kind}:${sha256}`, async () => {
      this.parses++;
      return engineFor(kind).parse(await readFile(path), { limits: this.limits });
    });
  }

  /** The three-way merge of `key`, as a dry run. */
  merged(key: MergeKey): Promise<EngineMergeResult<AnyModel>> {
    return this.memo(`merge:${mergeId(key)}`, async () => {
      const { kind } = key;
      const [base, main, head] = await Promise.all([
        this.model(kind, key.base),
        this.model(kind, key.main),
        this.model(kind, key.head),
      ]);
      // the merge budget (COUNTERSIGN_LIMIT_MERGE_CELLS) is checked before any work
      return engineFor(kind).merge(base, main, head, key.resolutions, {
        limits: this.limits,
        ...(key.combineWords === false ? { combineWords: false } : {}),
      });
    });
  }

  /** A workbook model a task names. */
  async workbook(ref: ModelRef): Promise<WorkbookModel> {
    if ('blob' in ref) return this.model('xlsx', ref.blob);
    return asWorkbook((await this.merged(ref.merge)).model);
  }

  /** Row and column alignment of two models, cached by identity (models are never changed). */
  readonly diffContext = (a: WorkbookModel, b: WorkbookModel): DiffContext =>
    this.contexts.getOrCompute(a, b, () => buildDiffContext(a, b));

  workbookDiff(a: WorkbookModel, b: WorkbookModel): WorkbookDiff {
    return this.diffs.getOrCompute(a, b, () => diffWorkbooks(a, b, this.diffContext(a, b)));
  }

  /** Compute once per key, kept while it fits; the key must name every input. */
  memo<T>(key: string, compute: () => Promise<T>, sizeOf?: (value: T) => number): Promise<T> {
    // one cache holds every kind of entry, and each key names its kind
    return this.cache.getOrCompute(
      key,
      compute,
      sizeOf as ((value: unknown) => number) | undefined,
    ) as Promise<T>;
  }
}

/** One string naming a merge, for cache keys. */
export function mergeId(key: MergeKey): string {
  const words = key.combineWords === false ? ':words-apart' : '';
  return `${key.kind}:${key.base}:${key.main}:${key.head}:${JSON.stringify(key.resolutions)}${words}`;
}

export function asWorkbook(model: AnyModel): WorkbookModel {
  if (!('sheets' in model)) throw new Error('Expected a workbook model');
  return model;
}

export interface WorkContext {
  blobs: DiskBlobStore;
  limits: Limits;
  models: ModelStore;
}

/** JSON as bytes, to be sent on to a client as it is: the request thread never parses it. */
export function jsonBytes(value: unknown): Uint8Array {
  return new TextEncoder().encode(JSON.stringify(value));
}

/** A refusal thrown inside a task, sent to the request thread in words for the person. */
export class Refused extends Error {
  override name = 'Refused';
  constructor(readonly info: RefusalInfo) {
    super(info.message);
  }
}

/** The engine's own refusal of a file, which never quotes it; undefined for anything else. */
export function refusalOf(error: unknown): RefusalInfo | undefined {
  if (error instanceof Refused) return error.info;
  if (error instanceof EngineLimitError) return { code: 'too_large', message: error.message };
  if (error instanceof InvalidFileError || error instanceof InvalidEditError)
    return { code: 'invalid_request', message: error.message };
  return undefined;
}

/**
 * Run `fn`; anything it throws that is not the engine's refusal becomes a
 * refusal in the words of `fallback`, keeping what failed for the log.
 */
export async function refusingWith<T>(fallback: string, fn: () => Promise<T>): Promise<T> {
  try {
    return await fn();
  } catch (e) {
    const refusal = refusalOf(e);
    throw new Refused(
      refusal ?? { code: 'invalid_request', message: fallback, cause: errorInfo(e) },
    );
  }
}
