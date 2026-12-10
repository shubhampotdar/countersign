/**
 * How a task names a stored version's file: its content hash and, when the
 * app wrote it without recalculating some cells, those cells. The worker
 * marks them on the model it loads (tasks/context.ts), so every diff, check,
 * merge, page and evidence pack made from the version knows them. Two versions
 * can share bytes but not marks, so the marks are part of the name, and so of
 * every cache key made from it.
 */

/** Between the hash and the marks; never in a hash. */
const MARKS = '~';

export function modelRef(version: { blob: string; notRecalculated?: string | null }): string {
  const cells = version.notRecalculated ? (JSON.parse(version.notRecalculated) as string[]) : [];
  if (!cells.length) return version.blob;
  const sorted = [...new Set(cells)].toSorted();
  return `${version.blob}${MARKS}${encodeURIComponent(JSON.stringify(sorted))}`;
}

/** The hash a reference names, and its cells not recalculated. */
export function readModelRef(ref: string): { blob: string; notRecalculated: string[] } {
  const at = ref.indexOf(MARKS);
  if (at < 0) return { blob: ref, notRecalculated: [] };
  return {
    blob: ref.slice(0, at),
    notRecalculated: JSON.parse(decodeURIComponent(ref.slice(at + 1))) as string[],
  };
}

/** The stored file a reference names, for reading its bytes. */
export const blobOf = (ref: string): string => readModelRef(ref).blob;
