/**
 * A windowed comparison's tiles, asked for a few at a time (fifteenth web look, should 6): the
 * server runs four tasks a person, so a jump needing eight tiles once had half of them refused
 * and left blank until the person scrolled.
 */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { SheetWindow } from '../../src/shared/api/versions';
import { ApiError } from '../../src/web/api/client';
import { tileKey, tilesFor, type Tile } from '../../src/web/components/xlsx-diff/sheet-windows';
import { TILES_AT_ONCE, TileQueue } from '../../src/web/components/xlsx-diff/tile-queue';

/** A tile with no cells in it. */
const WINDOW = {
  sheet: { name: 'Model', rowCount: 2000, colCount: 200, colWidths: {}, merges: [] },
  cells: [],
  notes: {},
  noteAuthors: {},
} as unknown as SheetWindow;

/** A server whose answers the test gives one at a time. */
function server(): {
  queue: TileQueue;
  asked: string[];
  open: Map<string, { ok: () => void; refuse: (e: Error) => void }>;
  errors: string[];
} {
  const asked: string[] = [];
  const errors: string[] = [];
  const open = new Map<string, { ok: () => void; refuse: (e: Error) => void }>();
  const queue = new TileQueue({
    load: (tile: Tile) =>
      new Promise<SheetWindow>((resolve, reject) => {
        asked.push(tileKey(tile));
        open.set(tileKey(tile), {
          ok: () => resolve(WINDOW),
          refuse: reject,
        });
      }),
    onSheet: () => undefined,
    onError: (words) => errors.push(words),
    onChange: () => undefined,
  });
  queue.start();
  return { queue, asked, open, errors };
}

/** Eight tiles: 200 rows by 200 columns. */
const JUMP = tilesFor({ from: 1, to: 200 }, { from: 1, to: 200 });
const settle = async (): Promise<void> => {
  await vi.advanceTimersByTimeAsync(0);
};
const answer = async (open: Map<string, { ok: () => void }>, key: string): Promise<void> => {
  open.get(key)?.ok();
  open.delete(key);
  await settle();
};

beforeEach(() => {
  vi.useFakeTimers();
});
afterEach(() => {
  vi.useRealTimers();
});

describe('tiles asked for a few at a time', () => {
  it('a jump needing eight tiles asks for three, and the next as each comes in', async () => {
    expect(JUMP).toHaveLength(8);
    const { queue, asked, open } = server();
    queue.show(JUMP);
    expect(asked).toHaveLength(TILES_AT_ONCE);
    await answer(open, asked[0]);
    expect(asked).toHaveLength(TILES_AT_ONCE + 1);
    while (open.size > 0) await answer(open, [...open.keys()][0]);
    expect(asked).toHaveLength(8);
    expect(new Set(asked).size).toBe(8);
    expect(queue.stateOf(JUMP[7])).toBe('loaded');
    expect(queue.busy).toBe(false);
  });

  it('a jump elsewhere drops what the view it left was waiting for; nothing beyond the view is asked', async () => {
    const { queue, asked, open } = server();
    queue.show(JUMP);
    const there = tilesFor({ from: 1001, to: 1100 }, { from: 1, to: 50 });
    queue.show(there);
    while (open.size > 0) await answer(open, [...open.keys()][0]);
    // the three already asked come in; the five waiting for the view left are never asked
    expect(asked).toEqual([...asked.slice(0, TILES_AT_ONCE), tileKey(there[0])]);
  });

  it('a tile refused as too busy is asked for again on its own after Retry-After, without the view moving', async () => {
    const { queue, asked, open } = server();
    const one = JUMP.slice(0, 1);
    queue.show(one);
    open.get(asked[0])?.refuse(new ApiError('Too busy.', 'refused', 429, null, null, 2));
    open.clear();
    await settle();
    expect(queue.stateOf(one[0])).toBe('loading');
    await vi.advanceTimersByTimeAsync(1_900);
    expect(asked).toHaveLength(1);
    await vi.advanceTimersByTimeAsync(200);
    expect(asked).toEqual([asked[0], asked[0]]);
    await answer(open, asked[0]);
    expect(queue.stateOf(one[0])).toBe('loaded');
  });

  it('a long Retry-After (too many windows this minute) stops all asking until then, not just that tile', async () => {
    const { queue, asked, open } = server();
    queue.show(JUMP);
    const [first] = asked;
    open
      .get(first)
      ?.refuse(new ApiError('Too many parts of sheets asked for.', 'refused', 429, null, null, 30));
    open.delete(first);
    await settle();
    // the other two in flight come in; nothing more is asked while the server said to stop
    while (open.size > 0) await answer(open, [...open.keys()][0]);
    expect(asked).toHaveLength(TILES_AT_ONCE);
    await vi.advanceTimersByTimeAsync(29_000);
    expect(asked).toHaveLength(TILES_AT_ONCE);
    await vi.advanceTimersByTimeAsync(1_000);
    // then the refused tile first, and the rest in turn
    expect(asked.slice(TILES_AT_ONCE)[0]).toBe(first);
    expect(asked).toHaveLength(TILES_AT_ONCE * 2);
  });

  it('a tile that failed otherwise is said to have failed, and Try again asks for it', async () => {
    const { queue, asked, open } = server();
    const one = JUMP.slice(0, 1);
    queue.show(one);
    open.get(asked[0])?.refuse(new ApiError('Broken.', 'refused', 500));
    open.clear();
    await settle();
    expect(queue.stateOf(one[0])).toBe('failed');
    expect(queue.busy).toBe(false);
    queue.retry();
    expect(asked).toHaveLength(2);
  });

  it('a sheet left asks for nothing more, and a refused tile is not asked for later', async () => {
    const { queue, asked, open } = server();
    queue.show(JUMP.slice(0, 1));
    open.get(asked[0])?.refuse(new ApiError('Too busy.', 'refused', 503, null, null, 1));
    open.clear();
    await settle();
    queue.stop();
    await vi.advanceTimersByTimeAsync(5_000);
    expect(asked).toHaveLength(1);
  });

  it('tiles needed for a copy are asked for first, kept when the view moves, and said done once all are in', async () => {
    const { queue, asked, open } = server();
    queue.show(JUMP.slice(0, 1));
    const far = tilesFor({ from: 901, to: 1000 }, { from: 1, to: 150 });
    let done = false;
    void queue.need(far).then(() => (done = true));
    // the view moves on: what a copy needs stays asked for
    queue.show(tilesFor({ from: 401, to: 500 }, { from: 1, to: 50 }));
    while (open.size > 0) await answer(open, [...open.keys()][0]);
    for (const tile of far) expect(asked).toContain(tileKey(tile));
    expect(done).toBe(true);
  });

  it('a copy whose tile failed is refused with why', async () => {
    const { queue, asked, open } = server();
    const one = JUMP.slice(0, 1);
    const needed = queue.need(one);
    open.get(asked[0])?.refuse(new ApiError('Broken.', 'refused', 500));
    await expect(needed).rejects.toThrow('Broken.');
  });

  it('tiles already in are not asked for again', async () => {
    const { queue, asked, open } = server();
    const one = JUMP.slice(0, 1);
    queue.show(one);
    await answer(open, asked[0]);
    await queue.need(one);
    expect(asked).toHaveLength(1);
  });

  it('while it waits as the server said, it is busy, not failed: nothing is said as an error (sixteenth look, should 6)', async () => {
    for (const wait of [2, 30]) {
      const { queue, asked, open, errors } = server();
      const one = JUMP.slice(0, 1);
      queue.show(one);
      open.get(asked[0])?.refuse(new ApiError('Too busy.', 'refused', 429, null, null, wait));
      open.clear();
      await settle();
      expect(errors).toEqual([]);
      expect(queue.serverBusy).toBe(true);
      await vi.advanceTimersByTimeAsync(wait * 1000);
      await answer(open, asked[1]);
      expect(queue.serverBusy).toBe(false);
      expect(queue.stateOf(one[0])).toBe('loaded');
    }
  });

  it('a final failure is said as an error', async () => {
    const { queue, asked, open, errors } = server();
    queue.show(JUMP.slice(0, 1));
    open.get(asked[0])?.refuse(new ApiError('Broken.', 'refused', 500));
    await settle();
    expect(errors).toEqual(['Broken.']);
    expect(queue.serverBusy).toBe(false);
  });
});
