/**
 * A full garbage collection, where the process was started with
 * `--expose-gc` (the server and the bar are; a plain command line is not, and
 * then this does nothing). Called between the costliest phases of one
 * operation, so the next does not start while the last one's garbage is still
 * held: V8 collects when its heap fills, but buffers outside the heap (a
 * written file's compressed parts) count towards memory and not towards the
 * heap, and wait.
 */
export function collectGarbage(): void {
  (globalThis as { gc?: () => void }).gc?.();
}
