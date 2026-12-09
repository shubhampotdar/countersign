/**
 * Self-check for document merges (see xlsx/selfcheck.ts): re-diff the written
 * document against each side; every paragraph either side changed must be in
 * the result, and every difference must be explained by the other side's
 * changes or by a recorded decision.
 */
import { typedText } from '../common/conflicts';
import { must } from '../common/must';
import type { MergeConflict, SelfCheckResult } from '../types';
import { alignBlocks, diffDocs, normText } from './diff';
import type { DocModel } from './parse';

/** Messages quote at most this many characters of a paragraph. */
const QUOTE_LENGTH = 70;

function quote(text: string): string {
  return text.length > QUOTE_LENGTH ? `${text.slice(0, QUOTE_LENGTH)}…` : text;
}

/** The conflicts a person decided, by the starting point's paragraph index. */
interface Decisions {
  count: number;
  /** paragraphs whose conflict was decided, whatever the choice */
  decided: Set<number>;
  /** paragraphs decided to be deleted */
  deleted: Set<number>;
  /** wording typed by a person, normalised */
  typed: Set<string>;
}

function decisionsOf(conflicts: MergeConflict[]): Decisions {
  const decisions: Decisions = {
    count: 0,
    decided: new Set(),
    deleted: new Set(),
    typed: new Set(),
  };
  for (const conflict of conflicts) {
    if (conflict.resolution === undefined) continue;
    decisions.count++;
    // document conflict ids are "<kind>|<paragraph index at the starting point>"
    const index = Number(conflict.id.split('|')[1]);
    decisions.decided.add(index);
    if (conflict.resolution === 'delete') decisions.deleted.add(index);
    const typed = typedText(conflict.resolution);
    if (typed !== undefined) decisions.typed.add(normText(typed));
  }
  return decisions;
}

interface SideCheckInput {
  base: DocModel;
  /** the side whose changes must have arrived */
  side: DocModel;
  /** the other side, which the merged document is compared with */
  other: DocModel;
  merged: DocModel;
  /** names for messages, e.g. "The draft" and "Main" */
  sideName: string;
  otherName: string;
}

/**
 * Check one side's changes against the merged document; returns how many of
 * them were confirmed and adds a message to `residue` for each problem.
 */
function checkSide(
  input: SideCheckInput,
  decisions: Decisions,
  mergedTexts: Set<string>,
  residue: string[],
): number {
  const { base, side, other, merged, sideName, otherName } = input;
  let confirmed = 0;
  const sideDiff = diffDocs(base, side);
  const expected = new Set<string>();
  for (const block of sideDiff.blocks) {
    if (block.status !== 'modified' && block.status !== 'inserted') continue;
    const text = normText(
      side.blocks[must(block.newIndex, 'new index of a changed paragraph')].text,
    );
    expected.add(text);
    if (block.status === 'modified' && decisions.decided.has(must(block.oldIndex, 'old index')))
      continue;
    if (!text) continue;
    if (!mergedTexts.has(text)) {
      residue.push(`${sideName}’s paragraph “${quote(text)}” is missing from the merged document.`);
      continue;
    }
    confirmed++;
  }
  const deletedBySide = new Set(
    sideDiff.blocks
      .filter((block) => block.status === 'deleted')
      .map((block) => must(block.oldIndex, 'old index of a deleted paragraph')),
  );
  const otherToBase = new Map<number, number>();
  for (const pair of alignBlocks(base, other))
    if (pair.a !== null && pair.b !== null) otherToBase.set(pair.b, pair.a);
  const keptByDecision = [...decisions.decided].some((index) => !decisions.deleted.has(index));
  for (const block of diffDocs(other, merged).blocks) {
    if (block.status === 'modified' || block.status === 'inserted') {
      const text = normText(merged.blocks[must(block.newIndex, 'new index')].text);
      if (!text || expected.has(text) || decisions.typed.has(text)) continue;
      // a paragraph the other side deleted but a person decided to keep
      if (keptByDecision && side.blocks.some((sideBlock) => normText(sideBlock.text) === text))
        continue;
      residue.push(`Unexplained paragraph (compared with ${otherName}): “${quote(text)}”.`);
    } else if (block.status === 'deleted') {
      const otherIndex = must(block.oldIndex, 'old index of a deleted paragraph');
      const text = normText(other.blocks[otherIndex].text);
      if (!text) continue;
      const baseIndex = otherToBase.get(otherIndex);
      if (baseIndex === undefined) {
        residue.push(
          `${otherName}’s new paragraph “${quote(text)}” is missing from the merged document.`,
        );
        continue;
      }
      const explained =
        deletedBySide.has(baseIndex) ||
        decisions.deleted.has(baseIndex) ||
        decisions.decided.has(baseIndex);
      if (!explained)
        residue.push(
          `Paragraph “${quote(text)}” disappeared although ${sideName.toLowerCase()} did not delete it.`,
        );
    }
  }
  return confirmed;
}

export function selfCheckDocx(
  base: DocModel,
  main: DocModel,
  draft: DocModel,
  merged: DocModel,
  conflicts: MergeConflict[],
): SelfCheckResult {
  const residue: string[] = [];
  const decisions = decisionsOf(conflicts);
  const mergedTexts = new Set(merged.blocks.map((block) => normText(block.text)));
  const fromDraft = checkSide(
    { base, side: draft, other: main, merged, sideName: 'The draft', otherName: 'Main' },
    decisions,
    mergedTexts,
    residue,
  );
  const fromMain = checkSide(
    { base, side: main, other: draft, merged, sideName: 'Main', otherName: 'the draft' },
    decisions,
    mergedTexts,
    residue,
  );
  return {
    ok: residue.length === 0,
    confirmed: { fromMain, fromDraft, decisions: decisions.count },
    residue: [...new Set(residue)],
  };
}
