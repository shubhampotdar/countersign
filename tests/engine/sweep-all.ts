/**
 * The whole fast-forward sweep (tests/engine/builders/sweep.ts) over every
 * real workbook and document, both directions: what became of each
 * mutation, the silent ones listed. The normal suite runs a sample
 * (tests/engine/fast-forward.test.ts). Each mutation is also compared with
 * its file both ways under the comparison guards (builders/comparison.ts):
 * the counts are what is listed, and an empty comparison is of equal models
 * (review 9, item 12); a pair that breaks one is listed.
 *
 * Run: npx tsx tests/engine/sweep-all.ts [xlsx|docx] [file name filter]
 */
import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { validatePackage } from '../../src/engine/common/validate';
import { docxEngine } from '../../src/engine/docx/engine';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { comparisonFaults } from './builders/comparison';
import { mutations, sweepOne, type Kind, type Outcome } from './builders/sweep';
import { isKind } from '../../src/engine/common/file-kinds';

const ROOT = fileURLToPath(new URL('../fixtures/real', import.meta.url));
const kinds: Kind[] = process.argv[2] ? [process.argv[2] as Kind] : ['xlsx', 'docx'];
const filter = process.argv[3] ?? '';
const started = performance.now();
const tally: Record<Outcome, number> = { invalid: 0, carried: 0, named: 0, refused: 0, silent: 0 };
const silent: string[] = [];
let merges = 0;
let compared = 0;
const guarded: string[] = [];
for (const kind of kinds) {
  for (const name of readdirSync(join(ROOT, kind)).filter(
    (file) => isKind(file, kind) && file.includes(filter),
  )) {
    const base = readFileSync(join(ROOT, kind, name));
    const engine = kind === 'xlsx' ? xlsxEngine : docxEngine;
    const baseModel = await engine.parse(base);
    const valid = new Set(
      validatePackage(base, { cells: true }).map((p) => `${p.where}|${p.message}`),
    );
    for (const mutation of await mutations(base)) {
      // the comparison guards, on a mutation someone could upload
      try {
        const fresh = validatePackage(mutation.bytes, { cells: true });
        if (!fresh.some((p) => !valid.has(`${p.where}|${p.message}`))) {
          const model = await engine.parse(mutation.bytes);
          for (const [a, b, way] of [
            [baseModel, model, '->'],
            [model, baseModel, '<-'],
          ] as const) {
            compared++;
            for (const fault of comparisonFaults(kind, a, b, engine.diff as never))
              guarded.push(`${name} ${way} ${mutation.key}: ${fault}`);
          }
        }
      } catch {
        // refused by the reader: not a version
      }
      for (const mirror of [false, true]) {
        const { outcome } = await sweepOne(kind, base, mutation, mirror);
        merges++;
        tally[outcome]++;
        if (outcome === 'silent')
          silent.push(`${mirror ? 'Main ' : 'draft'} ${name}: ${mutation.key}`);
      }
    }
  }
}
for (const line of silent) console.log(`silent  ${line}`);
for (const line of guarded) console.log(`guard   ${line}`);
console.log(`${compared} comparisons under the guards: ${guarded.length} faults`);
console.log(
  `${merges} merges in ${((performance.now() - started) / 1000).toFixed(0)} s: ${JSON.stringify(tally)}`,
);
