/** The document engine: Word files (.docx) behind the common FileEngine contract. */
import { docxChecks } from '../checks/docx-checks';
import { limitsOf } from '../common/limits';
import type { FileEngine } from '../types';
import { alignBlocks, diffDocs, normText } from './diff';
import { mergeDocs } from './merge';
import { parseDocx } from './parse';
import { selfCheckDocx } from './selfcheck';
import { writeMergedDocx } from './write';

/** How much of a paragraph an anchor keeps to show when it can no longer be followed. */
const EXCERPT_LENGTH = 80;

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
      write: async (sources, options) => ({
        buffer: await writeMergedDocx(result.origins, sources, limitsOf(options)),
        writer: 'patch',
        notices: [],
      }),
      selfCheck: (written) => selfCheckDocx(base, main, branch, written, result.conflicts),
    };
  },
  checks: docxChecks,
  mapAnchor(from, to, anchor) {
    if (anchor.block === undefined) return anchor;
    const pair = alignBlocks(from, to).find((p) => p.a === anchor.block);
    if (!pair || pair.b === null) return null;
    const target = to.blocks[pair.b];
    return {
      ...anchor,
      block: pair.b,
      excerpt: normText(target?.text ?? '').slice(0, EXCERPT_LENGTH),
    };
  },
};
