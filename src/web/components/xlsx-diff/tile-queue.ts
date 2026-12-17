/**
 * The tiles of one sheet of one stored version, asked for a few at a time (R5). The server runs
 * only a few tasks a person at once, so at most TILES_AT_ONCE tiles are asked for together and
 * the rest wait their turn. Only tiles in view wait: a new view replaces them (a jump drops those
 * of the view it left), and nothing beyond the view is fetched ahead. A tile the server refuses
 * with Retry-After (too busy) is asked for again on its own once that time has passed; one that
 * failed otherwise is asked for again when the view next moves over it, or on Try again. Tiles a
 * copy needs (`need`) go before those in view and stay asked for when the view moves.
 */
import type { SheetWindow } from '../../../shared/api/versions';
import { errorMessage, toApiError } from '../../api/client';
import type { SheetModel } from '../../../engine/browser';
import { tileKey, withWindow, type Tile } from './sheet-windows';

/**
 * A Retry-After longer than this is the server's limit on windows a minute (up to 60 s), or its
 * queue full with this workspace's files (10 s): all asking stops until then, as more would only
 * be refused too. A shorter one (2 s: the person's tasks are all busy) holds back only the tile
 * refused. All are 429 rate_limited, told apart by how long the server asks to wait.
 */
export const QUICK_RETRY_MOST_SECONDS = 5;

/** Below the server's four tasks a person, leaving one for whatever else the page asks. */
export const TILES_AT_ONCE = 3;

/** Whether a tile is in (a cell missing from it is empty in the file), on its way, or failed. */
export type TileState = 'loaded' | 'loading' | 'failed';

export interface TileQueueEvents {
  /** asks the server for one tile */
  load: (tile: Tile) => Promise<SheetWindow>;
  /** a tile came: the sheet with every tile in so far */
  onSheet: (sheet: SheetModel) => void;
  onError: (words: string) => void;
  /** any tile's state changed */
  onChange: () => void;
}

export class TileQueue {
  private readonly loaded = new Set<string>();
  private readonly inFlight = new Set<string>();
  private readonly failed = new Set<string>();
  private readonly later = new Map<string, ReturnType<typeof setTimeout>>();
  /** tiles the server said to ask for again later, until one comes or fails for good */
  private readonly waitedOn = new Set<string>();
  private waiting: Tile[] = [];
  /** tiles a copy waits for: asked before those in view, never dropped by a new view */
  private needed: Tile[] = [];
  private needs: { keys: Set<string>; done: () => void; fail: (error: Error) => void }[] = [];
  private view: Tile[] = [];
  private stopped = true;
  private model: SheetModel | undefined;
  /** the server said to stop asking for a while: nothing is asked until this fires */
  private pause: ReturnType<typeof setTimeout> | null = null;

  constructor(private readonly events: TileQueueEvents) {}

  /** The tiles in view now, nearest the top-left first: they replace those waiting. */
  show(view: Tile[]): void {
    this.view = view;
    this.waiting = view.filter((tile) => this.wanted(tileKey(tile)));
    this.pump();
  }

  /** Loads these tiles, whatever is in view: done once all are in, refused if one fails. */
  need(tiles: Tile[]): Promise<void> {
    const missing = tiles.filter((tile) => !this.loaded.has(tileKey(tile)));
    if (missing.length === 0) return Promise.resolve();
    return new Promise((done, fail) => {
      this.needs.push({ keys: new Set(missing.map(tileKey)), done, fail });
      for (const tile of missing) {
        this.failed.delete(tileKey(tile));
        if (this.wanted(tileKey(tile))) this.needed.push(tile);
      }
      this.pump();
    });
  }

  /** Asks again for the tiles in view that failed. */
  retry(): void {
    this.failed.clear();
    this.show(this.view);
  }

  /** The cells of every tile in so far; undefined until the first comes. */
  get sheet(): SheetModel | undefined {
    return this.model;
  }

  stateOf(tile: Tile): TileState {
    const key = tileKey(tile);
    if (this.loaded.has(key)) return 'loaded';
    return this.failed.has(key) ? 'failed' : 'loading';
  }

  /** Waiting as the server said (Retry-After) before asking again: not a failure, said politely. */
  get serverBusy(): boolean {
    // one the view has moved away from meanwhile is waited for no more
    const pending = new Set([...this.waiting, ...this.needed].map(tileKey));
    return [...this.waitedOn].some(
      (key) => this.inFlight.has(key) || this.later.has(key) || pending.has(key),
    );
  }

  /** Tiles in view not in yet, failed ones aside. */
  get busy(): boolean {
    return (
      this.inFlight.size > 0 ||
      this.waiting.length > 0 ||
      this.needed.length > 0 ||
      this.later.size > 0 ||
      this.pause !== null
    );
  }

  /** Shown: asks for what is in view (made stopped, so that making one asks for nothing). */
  start(): void {
    this.stopped = false;
    this.pump();
  }

  /** The sheet was left: nothing more is asked for or reported. */
  stop(): void {
    this.stopped = true;
    for (const timer of this.later.values()) clearTimeout(timer);
    this.later.clear();
    this.waitedOn.clear();
    if (this.pause) clearTimeout(this.pause);
    this.pause = null;
    for (const n of this.needs) n.fail(new Error('The sheet was left before its cells came.'));
    this.needs = [];
  }

  /** A tile to ask for again: with what a copy needs if one waits for it, else with the view. */
  private requeue(tile: Tile): void {
    const key = tileKey(tile);
    if (this.needs.some((n) => n.keys.has(key))) this.needed.unshift(tile);
    else this.waiting.unshift(tile);
  }

  private settleNeeds(key: string, error: Error | null): void {
    this.needs = this.needs.filter((n) => {
      if (!n.keys.has(key)) return true;
      if (error) {
        n.fail(error);
        return false;
      }
      n.keys.delete(key);
      if (n.keys.size > 0) return true;
      n.done();
      return false;
    });
  }

  private wanted(key: string): boolean {
    return !this.loaded.has(key) && !this.inFlight.has(key) && !this.later.has(key);
  }

  private pump(): void {
    while (!this.stopped && this.pause === null && this.inFlight.size < TILES_AT_ONCE) {
      const tile = this.needed.shift() ?? this.waiting.shift();
      if (!tile) break;
      if (this.wanted(tileKey(tile))) this.ask(tile);
    }
    if (!this.stopped) this.events.onChange();
  }

  private ask(tile: Tile): void {
    const key = tileKey(tile);
    this.inFlight.add(key);
    this.failed.delete(key);
    this.events
      .load(tile)
      .then(
        (answer) => {
          // stopped meanwhile: asked again if started again (React may stop and start a queue)
          if (this.stopped) return void this.requeue(tile);
          this.loaded.add(key);
          this.waitedOn.delete(key);
          this.model = withWindow(this.model, answer);
          this.events.onSheet(this.model);
          this.settleNeeds(key, null);
        },
        (e: unknown) => {
          if (this.stopped) return void this.requeue(tile);
          const wait = toApiError(e).retryAfterSeconds;
          if (wait === null) {
            this.waitedOn.delete(key);
            this.failed.add(key);
            this.settleNeeds(key, new Error(errorMessage(e)));
            // a failure for good: said as one (the cell details offer Try again)
            this.events.onError(errorMessage(e));
            return;
          }
          // asked again by itself once the server says: busy, not failed
          this.waitedOn.add(key);
          if (wait > QUICK_RETRY_MOST_SECONDS) {
            // too many windows this minute, or the server's queue full: stop all asking, then start
            // again with this tile
            this.requeue(tile);
            if (this.pause) clearTimeout(this.pause);
            this.pause = setTimeout(() => {
              this.pause = null;
              this.pump();
            }, wait * 1000);
          } else {
            // too busy for now: this tile alone, once the server says, wherever the view is
            this.later.set(
              key,
              setTimeout(() => {
                this.later.delete(key);
                this.requeue(tile);
                this.pump();
              }, wait * 1000),
            );
          }
        },
      )
      .finally(() => {
        this.inFlight.delete(key);
        this.pump();
      });
  }
}
