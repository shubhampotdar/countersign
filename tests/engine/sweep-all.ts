/**
 * The whole fast-forward sweep (tests/engine/builders/sweep.ts) over every
 * real workbook and document, both directions: what became of each
 * mutation, the silent ones listed. The normal suite runs a sample
 * (tests/engine/fast-forward.test.ts).
 *
 * Run: npx tsx tests/engine/sweep-all.ts [xlsx|docx] [file name filter]
 */
import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { mutations, sweepOne, type Kind, type Outcome } from './builders/sweep';

const ROOT = fileURLToPath(new URL('../fixtures/real', import.meta.url));
const kinds: Kind[] = process.argv[2] ? [process.argv[2] as Kind] : ['xlsx', 'docx'];
const filter = process.argv[3] ?? '';
const started = performance.now();
const tally: Record<Outcome, number> = { invalid: 0, carried: 0, named: 0, refused: 0, silent: 0 };
const silent: string[] = [];
let merges = 0;
for (const kind of kinds) {
  for (const name of readdirSync(join(ROOT, kind)).filter(
    (file) => file.endsWith(`.${kind}`) && file.includes(filter),
  )) {
    const base = readFileSync(join(ROOT, kind, name));
    for (const mutation of await mutations(base))
      for (const mirror of [false, true]) {
        const { outcome } = await sweepOne(kind, base, mutation, mirror);
        merges++;
        tally[outcome]++;
        if (outcome === 'silent')
          silent.push(`${mirror ? 'Main ' : 'draft'} ${name}: ${mutation.key}`);
      }
  }
}
for (const line of silent) console.log(`silent  ${line}`);
console.log(
  `${merges} merges in ${((performance.now() - started) / 1000).toFixed(0)} s: ${JSON.stringify(tally)}`,
);
