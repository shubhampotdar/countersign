import type { FileEngine } from '../index';
import { docxChecks } from '../checks/docx-checks';
import { alignBlocks, diffDocs, normText, type DocDiff } from './diff';
import { mergeDocs } from './merge';
import { parseDocx, type DocModel } from './parse';
import { writeMergedDocx } from './write';
import { selfCheckDocx } from './selfcheck';

export const docxEngine: FileEngine<DocModel, DocDiff> = {
  kind: 'docx',
  label: 'Word document',
  mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  parse: parseDocx,
  diff: diffDocs,
  merge(base, main, branch, resolutions) {
    const r = mergeDocs(base, main, branch, resolutions);
    return {
      model: r.model,
      conflicts: r.conflicts,
      unresolved: r.unresolved,
      stats: r.stats,
      write: async (src) => ({ buffer: await writeMergedDocx(r.origins, src), writer: 'patch' as const, notices: [] }),
      selfCheck: (written) => selfCheckDocx(base, main, branch, written, r.conflicts),
    };
  },
  checks: docxChecks,
  mapAnchor(from, to, anchor) {
    if (anchor.block === undefined) return anchor;
    const p = alignBlocks(from, to).find((x) => x.a === anchor.block);
    if (!p || p.b === null) return null;
    return { ...anchor, block: p.b, excerpt: normText(to.blocks[p.b].text).slice(0, 80) };
  },
};
