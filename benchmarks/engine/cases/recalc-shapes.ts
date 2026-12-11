/**
 * The six ordinary shapes of `recalc-shapes.ts` at the size where the
 * recalculation stops (the tenth review, should 1): a number typed in each
 * at the edge an edit allows, and each merged at the edge a merge allows
 * (it evaluates the workbook four times, and has half the budget), written,
 * read back and self-checked as the server does. Each case fails if the
 * engine did not recalculate, so it measures the work the budget lets in.
 */
import { xlsxEngine } from '../../../src/engine/xlsx/engine';
import { RECALC_SKIPPED } from '../../../src/engine/xlsx/recalc';
import { applyEditsDetailed } from '../../../src/engine/xlsx/write';
import { RECALC_SHAPES, type RecalcShape } from '../recalc-shapes';
import { operationCase, type OperationCases } from './types';
import { type MergeInput, loadWorkbooks } from './writes';

/** Throws when the notices say the formulas were not recalculated. */
function recalculated(notices: string[]): string[] {
  if (notices.includes(RECALC_SKIPPED)) throw new Error('the formulas were not recalculated');
  return notices;
}

const editCase = (name: string, shape: RecalcShape) =>
  operationCase({
    operation: 'applyEdits (recalculating)',
    what: `${name}: ${shape.what}; at ${shape.edge.edit.size.toLocaleString('en-US')} ${shape.unit}, the most an edit recalculates (${shape.edge.edit.stoppedBy}); ${shape.edit.input} typed in ${shape.edit.sheet}!${shape.edit.addr}`,
    prepare: async (): Promise<Buffer> => shape.build('base', shape.edge.edit.size),
    run: async (file: Buffer) =>
      recalculated((await applyEditsDetailed(file, [{ kind: 'set', ...shape.edit }])).notices),
  });

const mergeCase = (name: string, shape: RecalcShape) =>
  operationCase({
    operation: 'three-way merge (recalculating), written, read back, self-checked',
    what: `${name}: ${shape.what}; at ${shape.edge.merge.size.toLocaleString('en-US')} ${shape.unit}, the most a merge recalculates (${shape.edge.merge.stoppedBy}); Main and the draft each change one input`,
    prepare: async (): Promise<MergeInput> => {
      const n = shape.edge.merge.size;
      return {
        base: shape.build('base', n),
        main: shape.build('main', n),
        branch: shape.build('draft', n),
      };
    },
    load: loadWorkbooks,
    run: async (input: Awaited<ReturnType<typeof loadWorkbooks>>) => {
      const result = xlsxEngine.merge(...input.models, {});
      recalculated(result.notices ?? []);
      const written = await result.write(input.files);
      const check = result.selfCheck(await xlsxEngine.parse(written.buffer));
      if (!check.ok) throw new Error(`self-check failed: ${check.residue.slice(0, 3).join('; ')}`);
      return check;
    },
  });

export const CASES: OperationCases = Object.fromEntries(
  Object.entries(RECALC_SHAPES).flatMap(([name, shape]) => [
    [`recalc-shape-${name}-edit`, editCase(name, shape)],
    [`recalc-shape-${name}-merge`, mergeCase(name, shape)],
  ]),
);
