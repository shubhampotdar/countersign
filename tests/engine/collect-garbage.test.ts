/**
 * The engine collects garbage between its costliest phases. The installed
 * command line starts Node without `--expose-gc`, so the collector is reached
 * at run time: in a process started without the flag, `collectGarbage` finds
 * one, and it frees an object nothing holds.
 */
import { execFileSync } from 'node:child_process';
import path from 'node:path';
import { describe, expect, it } from 'vitest';

const root = path.resolve(import.meta.dirname, '../..');
const MODULE = path.join(root, 'src/engine/common/collect-garbage.ts');

/** Run `body` in a new Node process started without --expose-gc; returns what it prints. */
function withoutFlag(body: string): string {
  const script = `import { canCollectGarbage, collectGarbage } from ${JSON.stringify(MODULE)};\n${body}`;
  const options = (process.env.NODE_OPTIONS ?? '').replaceAll('--expose-gc', '');
  return execFileSync(
    process.execPath,
    [
      '--disable-warning=ExperimentalWarning',
      '--import',
      'tsx',
      '--input-type=module',
      '-e',
      script,
    ],
    { cwd: root, encoding: 'utf8', env: { ...process.env, NODE_OPTIONS: options } },
  ).trim();
}

describe('collectGarbage without --expose-gc', () => {
  it('finds a collector, which frees an object nothing holds', () => {
    const out = withoutFlag(`
      const before = typeof globalThis.gc;
      let held = { big: new Array(1_000_000).fill(1) };
      const ref = new WeakRef(held);
      held = undefined;
      await new Promise((resolve) => setTimeout(resolve, 0));
      collectGarbage();
      console.log(JSON.stringify({ before, can: canCollectGarbage(), freed: ref.deref() === undefined }));
    `);
    expect(JSON.parse(out)).toEqual({ before: 'undefined', can: true, freed: true });
  });
});
