/** The document engine: Word files (.docx) behind the common FileEngine contract. */
import { docxChecks } from '../checks/docx-checks';
import { lastPair } from '../common/last-pair';
import { checkLimit, limitsOf, type Limits } from '../common/limits';
import type { FileEngine } from '../types';
import { alignBlocks, diffDocs, normText } from './diff';
import { mergeDocs } from './merge';
import { parseDocx, type DocModel } from './parse';
import { oneAtATime } from '../common/one-at-a-time';
import { selfCheckDocx } from './selfcheck';
import { writeMergedDocx } from './write';

/** How much of a paragraph an anchor keeps to show when it can no longer be followed. */
const EXCERPT_LENGTH = 80;

/** Where each paragraph of one version went in another (null: deleted), kept for the next anchor on the same pair. */
const blockMapOf = lastPair(
  (from: DocModel, to: DocModel) =>
    new Map(
      alignBlocks(from, to).flatMap((pair) => (pair.a === null ? [] : [[pair.a, pair.b] as const])),
    ),
);

/** The limits to write with, after checking the merge stays within them (the file is read back with the same ones). */
function writableLimits(
  result: { model: DocModel },
  options: Parameters<typeof limitsOf>[0],
): Limits {
  const limits = limitsOf(options);
  checkLimit(limits, 'paragraphs', result.model.blocks.length);
  return limits;
}

export const docxEngine: FileEngine<'docx'> = {
  kind: 'docx',
  label: 'Word document',
  mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  parse: parseDocx,
  diff: diffDocs,
  merge(base, main, branch, resolutions) {
    const result = mergeDocs(base, main, branch, resolutions);
    return {
      model: result.model,
      conflicts: result.conflicts,
      unresolved: result.unresolved,
      stats: result.stats,
      write: (sources, options) =>
        oneAtATime(async () => {
          const written: string[] = [];
          const lost: string[] = [...(result.lost ?? [])];
          const buffer = await writeMergedDocx(
            result.origins,
            sources,
            writableLimits(result, options),
            result.items,
            written,
            lost,
          );
          // the merge's own simplifications, as the contract asks, and what the writer could not carry
          return {
            buffer,
            writer: 'patch' as const,
            notices: [...(result.notices ?? []), ...written],
            ...(lost.length ? { lost } : {}),
          };
        }),
      selfCheck: (written) => selfCheckDocx(base, main, branch, written, result.conflicts),
      ...(result.notices ? { notices: result.notices } : {}),
    };
  },
  checks: docxChecks,
  mapAnchor(from, to, anchor) {
    if (anchor.block === undefined) return anchor;
    const block = blockMapOf(from, to).get(anchor.block);
    if (block === undefined || block === null) return null;
    const target = to.blocks[block];
    return {
      ...anchor,
      block,
      excerpt: normText(target?.text ?? '').slice(0, EXCERPT_LENGTH),
    };
  },
};
