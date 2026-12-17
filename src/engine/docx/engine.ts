/** The document engine: Word files (.docx) behind the common FileEngine contract. */
import { docxChecks } from '../checks/docx-checks';
import { lastPair } from '../common/last-pair';
import { checkLimit, limitsOf, type Limits } from '../common/limits';
import type { EngineMergeResult, FileEngine } from '../types';
import { alignBlocks, diffDocs, normText } from './diff';
import { mergeDocs } from './merge';
import { parseDocx, type DocModel } from './parse';
import { oneAtATime } from '../common/one-at-a-time';
import { WrittenVerdicts } from '../common/written-faults';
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

/** Most paragraphs the notice of combined edits quotes before it counts the rest. */
const COMBINED_NAMED = 5;

/** The sentence naming the paragraphs that hold both sides' edits; undefined when none. */
function combinedNotice(combined: string[] | undefined): string | undefined {
  if (!combined?.length) return undefined;
  const named = combined.slice(0, COMBINED_NAMED).join(', ');
  const more = combined.length - COMBINED_NAMED;
  return `${combined.length === 1 ? 'One paragraph holds' : `${combined.length} paragraphs hold`} both Main’s edit and the draft’s, which changed different sentences: ${named}${more > 0 ? ` and ${more} more` : ''}. Read ${combined.length === 1 ? 'it' : 'them'} through before merging.`;
}

export const docxEngine: FileEngine<'docx'> = {
  kind: 'docx',
  label: 'Word document',
  mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  parse: parseDocx,
  diff: diffDocs,
  merge(base, main, branch, resolutions, mergeOptions) {
    const result = mergeDocs(base, main, branch, resolutions, {
      combineWords: mergeOptions?.combineWords,
    });
    // the paragraphs that hold both sides' edits are said, never silent (diff plan E7)
    const combined = combinedNotice(result.combinedQuoted);
    const notices = [...(result.notices ?? []), ...(combined ? [combined] : [])];
    // this merge's verdicts on the files it writes: its own, never another merge's
    const verdicts = new WrittenVerdicts();
    const merged: EngineMergeResult<DocModel> & Pick<typeof result, 'placed' | 'combined'> = {
      model: result.model,
      conflicts: result.conflicts,
      unresolved: result.unresolved,
      stats: result.stats,
      // for each conflict, the merged blocks its outcome occupies (DocMergeResult.placed); not in
      // EngineMergeResult yet, so an extra property here
      placed: result.placed,
      // every combined paragraph with its merged block (DocMergeResult.combined); absent when none
      ...(result.combined ? { combined: result.combined } : {}),
      write: (sources, options) =>
        oneAtATime(async () => {
          const written: string[] = [];
          const lost: string[] = [...(result.lost ?? [])];
          const faults: string[] = [];
          const buffer = await writeMergedDocx(
            result.origins,
            sources,
            writableLimits(result, options),
            result.items,
            written,
            lost,
            faults,
          );
          verdicts.record(buffer, { unmerged: [], faults });
          // the merge's own simplifications, as the contract asks, and what the writer could not carry
          return {
            buffer,
            writer: 'patch' as const,
            notices: [...notices, ...written],
            ...(lost.length ? { lost } : {}),
          };
        }),
      selfCheck: (written) => {
        // this merge's verdict on the file it wrote, set on the model read back (none for any other file)
        const { faults } = verdicts.of(written);
        if (faults.length) written.faults = [...faults];
        else delete written.faults;
        return selfCheckDocx(base, main, branch, written, result.conflicts);
      },
      ...(notices.length ? { notices } : {}),
    };
    return merged;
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
