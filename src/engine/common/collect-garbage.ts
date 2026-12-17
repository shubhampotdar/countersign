/**
 * A full garbage collection. Called between the costliest phases of one
 * operation, so the next does not start while the last one's garbage is still
 * held: V8 collects when its heap fills, but buffers outside the heap (a
 * written file's compressed parts) count towards memory and not towards the
 * heap, and wait.
 *
 * The server and the bar start Node with `--expose-gc`; the installed command
 * line does not. Without it, the collector is reached once by turning the flag
 * on at run time and reading `gc` from a fresh context, where V8 puts it; if
 * that fails, this does nothing.
 */
import { setFlagsFromString } from 'node:v8';
import { runInNewContext } from 'node:vm';

let found: (() => void) | null | undefined;

/** The collector: the global one, or one exposed at run time; null when there is none. */
function collector(): (() => void) | null {
  const global = (globalThis as { gc?: () => void }).gc;
  if (typeof global === 'function') return global;
  if (found !== undefined) return found;
  try {
    setFlagsFromString('--expose-gc');
    const gc: unknown = runInNewContext('gc');
    found = typeof gc === 'function' ? (gc as () => void) : null;
  } catch {
    found = null;
  }
  return found;
}

export function collectGarbage(): void {
  collector()?.();
}

/** Whether `collectGarbage` reaches a collector in this process (for tests). */
export function canCollectGarbage(): boolean {
  return collector() !== null;
}
