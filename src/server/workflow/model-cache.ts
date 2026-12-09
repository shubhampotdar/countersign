/**
 * Parsing a large workbook takes seconds, and one change request page needs
 * the same few models, diffs and merges many times. This cache keeps them.
 *
 * Everything cached here is keyed by content hash (or by the identity of an
 * immutable model), so an entry can never go stale; the size limits only
 * bound memory.
 */
import {
  type AnyModel,
  buildDiffContext,
  type DiffContext,
  diffWorkbooks,
  engineFor,
  type FileKind,
  type ModelOf,
  type WorkbookDiff,
  type WorkbookModel,
} from '../../engine';
import type { StorageAdapter } from '../storage/StorageAdapter';

/** Parsed models kept in memory. A large workbook model is tens of megabytes. */
const MODEL_CACHE_SIZE = 200;
/** Diffs, merges, written merge files and anchor mappings kept in memory. */
const RESULT_CACHE_SIZE = 300;

/** Drop the oldest entries (Maps iterate in insertion order) until `map` has at most `limit`. */
function trimToSize(map: Map<string, unknown>, limit: number): void {
  for (const key of map.keys()) {
    if (map.size <= limit) return;
    map.delete(key);
  }
}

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

export class ModelCache {
  private readonly models = new Map<string, Promise<AnyModel>>();
  private readonly results = new Map<string, unknown>();
  private readonly contexts = new PairCache<DiffContext>();
  private readonly diffs = new PairCache<WorkbookDiff>();

  constructor(private readonly storage: StorageAdapter) {}

  /** The parsed model of a stored file. */
  get<K extends FileKind>(kind: K, blob: string): Promise<ModelOf<K>> {
    const key = `${kind}:${blob}`;
    const cached = this.models.get(key);
    // the key includes the kind, so the entry was parsed by this kind's engine
    if (cached) return cached as Promise<ModelOf<K>>;
    const parsed = this.storage.get(blob).then((buf) => engineFor(kind).parse(buf));
    this.models.set(key, parsed);
    // a failed parse is not cached: the next request tries again and reports the error itself
    parsed.catch(() => this.models.delete(key));
    trimToSize(this.models, MODEL_CACHE_SIZE);
    return parsed;
  }

  /**
   * Row and column alignment between two workbook models. Cached by object
   * identity, which is safe because models from `get()` and merge results are
   * never mutated. An arrow function so it can be handed to the engine as is.
   */
  readonly diffContext = (a: WorkbookModel, b: WorkbookModel): DiffContext =>
    this.contexts.getOrCompute(a, b, () => buildDiffContext(a, b));

  /** The semantic diff of two workbook models, cached by identity like `diffContext`. */
  workbookDiff(a: WorkbookModel, b: WorkbookModel): WorkbookDiff {
    return this.diffs.getOrCompute(a, b, () => diffWorkbooks(a, b, this.diffContext(a, b)));
  }

  /**
   * Compute once per key. The key must name every input (content hashes,
   * resolutions), since the value is reused for as long as it stays cached.
   * A promise is cached as is, so concurrent callers share one computation.
   */
  memoize<T>(key: string, compute: () => T): T {
    if (this.results.has(key)) return this.results.get(key) as T;
    const value = compute();
    this.results.set(key, value);
    trimToSize(this.results, RESULT_CACHE_SIZE);
    return value;
  }

  /** Like `memoize` for an async computation, but only a successful result is kept. */
  async memoizeResult<T>(key: string, compute: () => Promise<T>): Promise<T> {
    if (this.results.has(key)) return this.results.get(key) as T;
    const value = await compute();
    this.results.set(key, value);
    trimToSize(this.results, RESULT_CACHE_SIZE);
    return value;
  }
}

/** Narrow a model whose file is known to be a workbook. */
export function asWorkbook(model: AnyModel): WorkbookModel {
  if (!('sheets' in model)) throw new Error('Expected a workbook model');
  return model;
}
