/**
 * A returned copy the server has read and holds (for `COPY_TOKEN_MINUTES`, and only until a draft
 * is made from it), kept with what the person typed about it, so a reload loses neither. Kept per
 * person, like everything in the registry; Cancel throws it away.
 */
import { COPY_TOKEN_MINUTES, type PlacedCopy } from '../../shared/api/files';
import { KEPT, readKept, writeKept } from '../kept';

const MINUTE_MS = 60_000;

export interface HeldCopy {
  /** the chosen file's name, which the draft keeps as its original name */
  fileName: string;
  /** what the server made of it, with the token that holds it; null once the server refused it */
  placed: PlacedCopy | null;
  /** when the server stops holding it, in this browser's clock */
  until: number;
  /** the draft name and the note, as typed */
  name: string;
  message: string;
}

/** When the server stops holding a copy read now. */
export function holdUntil(now: number): number {
  return now + COPY_TOKEN_MINUTES * MINUTE_MS;
}

/** The copy kept for `fileId`, if any and if it reads as one. */
export function readHeld(fileId: number): HeldCopy | null {
  const text = readKept(KEPT.placedCopy(fileId));
  if (!text) return null;
  try {
    const held = JSON.parse(text) as Partial<HeldCopy>;
    if (typeof held.fileName !== 'string' || typeof held.until !== 'number') return null;
    return {
      fileName: held.fileName,
      placed: held.placed ?? null,
      until: held.until,
      name: typeof held.name === 'string' ? held.name : '',
      message: typeof held.message === 'string' ? held.message : '',
    };
  } catch {
    // written by an older version of the app, or by hand: nothing usable
    return null;
  }
}

/** Keeps `held` for `fileId`; null forgets it. */
export function writeHeld(fileId: number, held: HeldCopy | null): void {
  writeKept(KEPT.placedCopy(fileId), held ? JSON.stringify(held) : '');
}

/** Whether the server still holds the copy, as far as this browser can tell. */
export function stillHeld(held: HeldCopy, now: number): held is HeldCopy & { placed: PlacedCopy } {
  return held.placed !== null && held.until > now;
}
