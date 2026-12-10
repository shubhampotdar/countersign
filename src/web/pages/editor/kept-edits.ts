/**
 * The editor's unsaved edits, kept above anything a reload can take off the screen: in this tab's
 * session storage, per draft, with the version they were made on (which the editor shows) and the
 * version the next save is made on (the same, until the person puts them on a newer one). Only the
 * person removes them: by saving, or by discarding them.
 */
import type { FileKind } from '../../../shared/api/engine';
import { keptStorage } from '../../components/useKeptText';

export interface KeptEdits<E> {
  kind: FileKind;
  /** the version the edits were made on: the editor shows it */
  openedOn: number;
  /** the version the next save is made on */
  savingOn: number;
  edits: E;
  message: string;
}

const keyOf = (draftId: number): string => `editor:${draftId}`;

const isRecord = (value: unknown): value is Record<string, unknown> =>
  typeof value === 'object' && value !== null;

/** The edits kept for a draft's `kind` of file; null when there are none (or they are unreadable). */
export function readKeptEdits<E>(draftId: number, kind: FileKind): KeptEdits<E> | null {
  const text = keptStorage.read(keyOf(draftId));
  if (!text) return null;
  try {
    const kept: unknown = JSON.parse(text);
    if (
      !isRecord(kept) ||
      kept.kind !== kind ||
      typeof kept.openedOn !== 'number' ||
      typeof kept.savingOn !== 'number' ||
      typeof kept.message !== 'string' ||
      !isRecord(kept.edits)
    ) {
      return null;
    }
    // written by keepEdits below for the same kind of file
    return kept as unknown as KeptEdits<E>;
  } catch {
    return null;
  }
}

/** Keeps the edits, or forgets them (null) once saved or discarded. */
export function keepEdits<E>(draftId: number, kept: KeptEdits<E> | null): void {
  keptStorage.write(keyOf(draftId), kept ? JSON.stringify(kept) : '');
}
