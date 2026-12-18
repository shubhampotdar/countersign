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
  type SheetModel,
  type WorkbookDiff,
  type WorkbookModel,
} from '../../../engine';
import type { DiskBlobStore } from '../../blobs/disk-blob-store';
import { errorInfo } from '../../log';
import { ByteLru } from '../lru';
import { readModelRef } from '../model-ref';
import { markNotRecalculated } from '../../../engine/xlsx/recalc';
import type { RefusalInfo } from '../protocol';
import { foldForFind } from '../../../shared/api/versions';
import { shownText } from './shown-text';
import type { RowKey } from '../../../shared/api/files';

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
  /**
   * workbooks only: the columns the person chose to match each sheet's rows by (R3, E5), for
   * both alignments, base to Main and base to draft. Absent when none, so every key made before
   * keys were taken still names the same merge
   */
  rowKeys?: readonly RowKey[];
}

/** A workbook model: a stored file, or the result of a merge not yet written. */
export type ModelRef = { blob: string } | { merge: MergeKey };

/**
 * A cache keyed by object identity on both sides, and by the row keys the pair is compared with:
 * `(a, b, keys) -> value`.
 */
class PairCache<V> {
  private readonly byFirst = new WeakMap<object, WeakMap<object, Map<string, V>>>();

  getOrCompute(a: object, b: object, keys: string, compute: () => V): V {
    let inner = this.byFirst.get(a);
    if (!inner) {
      inner = new WeakMap();
      this.byFirst.set(a, inner);
    }
    let byKeys = inner.get(b);
    if (!byKeys) {
      byKeys = new Map();
      inner.set(b, byKeys);
    }
    let value = byKeys.get(keys);
    if (value === undefined) {
      value = compute();
      byKeys.set(keys, value);
    }
    return value;
  }
}

/** Row keys as one string, in any letters and order: '' for none. */
export function rowKeysId(keys: readonly RowKey[] | undefined): string {
  if (!keys?.length) return '';
  return keys
    .map((k) => `${k.sheet.toLowerCase()}\t${k.column}`)
    .toSorted()
    .join('\n');
}

/** A cell as a find reads it: where it is, and what it shows and its formula, folded. */
export interface FoldedCell {
  r: number;
  c: number;
  value: string;
  formula?: string;
}

/** How long a cell's folded text is kept, in characters for each of its own. */
export const FOLDED_MOST_PER_CHARACTER = 2;

/** Characters folded that count as one search: about as long to make as a search takes. */
export const FOLDED_PER_SEARCH = 1_000_000;

/**
 * The most characters a sheet's cells may hold together, shown texts and formulas, for it to be
 * searched: folded and kept, at most FOLDED_MOST_PER_CHARACTER times as many (about 48 MB here).
 * Past it a search is refused before any folding.
 */
export const FIND_SHEET_MOST = 12_000_000;

/** Characters folded at a time: a cell's text is folded only as far as is kept. */
const FOLD_CHUNK = 1024;

/**
 * `text` folded (foldForFind) to at most `most` characters, a chunk at a time, so a text folding
 * to many times its length is folded no further than is kept. Each character folds alone
 * (foldForFind), so this is the text folded whole and cut, without ever holding the whole fold.
 */
export function foldCapped(text: string, most: number): string {
  const parts: string[] = [];
  let length = 0;
  for (let at = 0; at < text.length && length < most;) {
    let end = Math.min(text.length, at + FOLD_CHUNK);
    // never between the two halves of a character past U+FFFF
    if (end < text.length && /[\uDC00-\uDFFF]/.test(text[end])) end++;
    const folded = foldForFind(text.slice(at, end));
    parts.push(length + folded.length > most ? folded.slice(0, most - length) : folded);
    length += folded.length;
    at = end;
  }
  return parts.join('');
}

/** `text` folded, kept to FOLDED_MOST_PER_CHARACTER times its length; the characters kept, counted. */
function foldKept(text: string, made: { characters: number }): string {
  const folded = foldCapped(text, FOLDED_MOST_PER_CHARACTER * text.length);
  made.characters += folded.length;
  return folded;
}

/** Bytes a sheet's folded cells take: two for each character, and each cell's own. */
function foldedBytes(cells: readonly FoldedCell[]): number {
  let bytes = 0;
  for (const cell of cells) bytes += 64 + 2 * (cell.value.length + (cell.formula?.length ?? 0));
  return bytes;
}

export class ModelStore {
  private readonly cache: ByteLru<unknown>;
  /** files parsed so far, each a cache miss: what a task cost beyond what was kept (pool.ts) */
  parses = 0;
  /** searches' worth of folding done so far, one for each FOLDED_PER_SEARCH characters (pool.ts) */
  folds = 0;
  /** a number for each sheet folded, naming its fold in the cache */
  private readonly sheetIds = new WeakMap<SheetModel, number>();
  private nextSheetId = 0;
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
        ...(key.rowKeys?.length ? { rowKeys: key.rowKeys } : {}),
      });
    });
  }

  /** A workbook model a task names. */
  async workbook(ref: ModelRef): Promise<WorkbookModel> {
    if ('blob' in ref) return this.model('xlsx', ref.blob);
    return asWorkbook((await this.merged(ref.merge)).model);
  }

  /**
   * Row and column alignment of two models, with the columns chosen to match rows by (E5); cached
   * by identity (models are never changed) and by the keys.
   */
  readonly diffContext = (
    a: WorkbookModel,
    b: WorkbookModel,
    rowKeys: readonly RowKey[] = [],
  ): DiffContext =>
    this.contexts.getOrCompute(a, b, rowKeysId(rowKeys), () =>
      buildDiffContext(a, b, undefined, rowKeys),
    );

  workbookDiff(a: WorkbookModel, b: WorkbookModel, rowKeys: readonly RowKey[] = []): WorkbookDiff {
    return this.diffs.getOrCompute(a, b, rowKeysId(rowKeys), () =>
      diffWorkbooks(a, b, this.diffContext(a, b, rowKeys)),
    );
  }

  /**
   * This store as a task comparing versions of one file sees it: every comparison it makes is
   * made with that file's row keys (E5). Everything else is this store's, counts included.
   */
  keyed(rowKeys: readonly RowKey[]): ModelStore {
    if (!rowKeys.length) return this;
    const diffContext = (a: WorkbookModel, b: WorkbookModel): DiffContext =>
      this.diffContext(a, b, rowKeys);
    const workbookDiff = (a: WorkbookModel, b: WorkbookModel): WorkbookDiff =>
      this.workbookDiff(a, b, rowKeys);
    return new Proxy(this, {
      get(store, name) {
        if (name === 'diffContext') return diffContext;
        if (name === 'workbookDiff') return workbookDiff;
        const value: unknown = Reflect.get(store, name, store);
        return typeof value === 'function' ? (value as () => unknown).bind(store) : value;
      },
    });
  }

  /**
   * A sheet's cells as "Find in this sheet" reads them, folded (foldForFind) once for every search
   * of it while it is kept: in this cache, counted against its budget as a model is, so a fold
   * left over never crowds out later work. Each cell's folded text is kept to
   * FOLDED_MOST_PER_CHARACTER times its length (a few characters fold to many, "ﷺ" to 18), and
   * folded no further. A sheet holding more than FIND_SHEET_MOST characters is refused before any
   * folding. Folding counts as searches (`folds`, charged to the asker's searches alone): one for
   * each FOLDED_PER_SEARCH characters kept.
   */
  async folded(sheet: SheetModel): Promise<readonly FoldedCell[]> {
    let id = this.sheetIds.get(sheet);
    if (id === undefined) {
      id = this.nextSheetId++;
      this.sheetIds.set(sheet, id);
    }
    return this.memo(
      `fold:${id}`,
      () => {
        const cells = Object.values(sheet.cells);
        let characters = 0;
        for (const cell of cells)
          characters += shownText(cell).length + (cell.formula?.length ?? 0);
        if (characters > FIND_SHEET_MOST)
          throw new Refused({
            code: 'too_large',
            message: `This sheet is too large to search: its cells hold ${characters.toLocaleString('en-US')} characters, more than the ${FIND_SHEET_MOST.toLocaleString('en-US')} a search reads.`,
          });
        const made = { characters: 0 };
        const folded = cells.map((cell) => ({
          r: cell.r,
          c: cell.c,
          value: foldKept(shownText(cell), made),
          ...(cell.formula === undefined ? {} : { formula: foldKept(cell.formula, made) }),
        }));
        this.folds += Math.floor(made.characters / FOLDED_PER_SEARCH);
        return Promise.resolve(folded);
      },
      foldedBytes,
    );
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
  const keys = rowKeysId(key.rowKeys);
  return `${key.kind}:${key.base}:${key.main}:${key.head}:${JSON.stringify(key.resolutions)}${words}${keys ? `:keys:${keys}` : ''}`;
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
