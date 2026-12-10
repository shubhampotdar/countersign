/**
 * Caches bounded by bytes, not by entries (D13): one parsed workbook can
 * outweigh a thousand small results. The least recently used entry goes first.
 * Used by the request thread for results of engine work and by each worker
 * for parsed files.
 */

/** Rough heap sizes of V8's values, enough to bound a cache, not to account for memory exactly. */
const OBJECT_BYTES = 32;
const SLOT_BYTES = 8;
const STRING_BYTES = 16;
const FUNCTION_BYTES = 64;
/** Values nest no deeper than this in a model or a result; it also ends a walk round a cycle. */
const MAX_DEPTH = 64;

/**
 * About how many bytes `value` holds, counting what it reaches. Shared
 * objects are counted each time they are reached, so the estimate errs high.
 */
export function estimateBytes(value: unknown, depth = 0): number {
  if (typeof value === 'string') return STRING_BYTES + value.length;
  if (typeof value === 'function') return FUNCTION_BYTES;
  if (typeof value !== 'object' || value === null) return SLOT_BYTES;
  if (ArrayBuffer.isView(value)) return OBJECT_BYTES + value.byteLength;
  if (depth >= MAX_DEPTH) return OBJECT_BYTES;
  let bytes = OBJECT_BYTES;
  const inner = depth + 1;
  if (value instanceof Map) {
    for (const [k, v] of value) bytes += estimateBytes(k, inner) + estimateBytes(v, inner);
    return bytes;
  }
  if (value instanceof Set) {
    for (const v of value) bytes += estimateBytes(v, inner);
    return bytes;
  }
  if (Array.isArray(value)) {
    for (const item of value) bytes += SLOT_BYTES + estimateBytes(item, inner);
    return bytes;
  }
  for (const key in value)
    bytes += SLOT_BYTES + estimateBytes((value as Record<string, unknown>)[key], inner);
  return bytes;
}

interface Entry<V> {
  value: V;
  bytes: number;
}

export class ByteLru<V> {
  /** Maps iterate in insertion order: the first entry is the least recently used. */
  private readonly entries = new Map<string, Entry<V>>();
  private readonly pending = new Map<string, Promise<V>>();
  private used = 0;

  /** `budget`: the bytes the entries may hold together; 0 keeps nothing. */
  constructor(private readonly budget: number) {}

  /** The bytes held now. */
  get bytes(): number {
    return this.used;
  }

  get size(): number {
    return this.entries.size;
  }

  get(key: string): V | undefined {
    const entry = this.entries.get(key);
    if (!entry) return undefined;
    this.entries.delete(key);
    this.entries.set(key, entry);
    return entry.value;
  }

  has(key: string): boolean {
    return this.entries.has(key);
  }

  /** Keep `value`, dropping the least recently used until it fits; one larger than the budget is not kept. */
  set(key: string, value: V, bytes: number): void {
    this.delete(key);
    if (bytes > this.budget) return;
    this.entries.set(key, { value, bytes });
    this.used += bytes;
    for (const [oldest, entry] of this.entries) {
      if (this.used <= this.budget) break;
      this.entries.delete(oldest);
      this.used -= entry.bytes;
    }
  }

  delete(key: string): void {
    const entry = this.entries.get(key);
    if (!entry) return;
    this.entries.delete(key);
    this.used -= entry.bytes;
  }

  /** Drop everything, as a worker does when it runs short of memory. */
  clear(): void {
    this.entries.clear();
    this.used = 0;
  }

  /**
   * The cached value, or `compute()`'s, kept at the size `sizeOf` gives.
   * Callers asking for one key at once share one computation; a failure is
   * not kept, so the next caller tries again.
   */
  async getOrCompute(
    key: string,
    compute: () => Promise<V>,
    sizeOf: (value: V) => number = estimateBytes,
  ): Promise<V> {
    const entry = this.entries.get(key);
    if (entry) return this.get(key) as V;
    const running = this.pending.get(key);
    if (running) return running;
    const started = compute();
    this.pending.set(key, started);
    try {
      const value = await started;
      this.set(key, value, sizeOf(value));
      return value;
    } finally {
      this.pending.delete(key);
    }
  }
}
