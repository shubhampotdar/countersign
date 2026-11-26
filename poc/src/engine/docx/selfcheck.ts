/**
 * Self-check for document merges (see xlsx/selfcheck.ts): re-diff the written
 * document against each side; every paragraph either side changed must be in
 * the result, and every difference must be explained by the other side's
 * changes or by a recorded decision.
 */
import type { MergeConflict } from '../xlsx/merge';
import { alignBlocks, diffDocs, normText } from './diff';
import type { DocModel } from './parse';

export interface SelfCheckResult {
  ok: boolean;
  confirmed: { fromMain: number; fromDraft: number; decisions: number };
  residue: string[];
}

const short = (s: string) => (s.length > 70 ? `${s.slice(0, 70)}…` : s);

export function selfCheckDocx(B: DocModel, O: DocModel, T: DocModel, M: DocModel, conflicts: MergeConflict[]): SelfCheckResult {
  const residue: string[] = [];
  const decidedBase = new Set<number>();
  const decidedDelete = new Set<number>();
  const customTexts = new Set<string>();
  let decisions = 0;
  for (const c of conflicts) {
    if (c.resolution === undefined) continue;
    decisions++;
    const g = Number(c.id.split('|')[1]);
    decidedBase.add(g);
    if (c.resolution === 'delete') decidedDelete.add(g);
    if (c.resolution.startsWith('custom:')) customTexts.add(normText(c.resolution.slice(7)));
  }
  const mTexts = new Map<string, number>();
  for (const b of M.blocks) mTexts.set(normText(b.text), (mTexts.get(normText(b.text)) ?? 0) + 1);

  const side = (S: DocModel, O2: DocModel, who: string, otherWho: string) => {
    let confirmed = 0;
    const dBS = diffDocs(B, S);
    const expected = new Set<string>();
    for (const b of dBS.blocks) {
      if (b.status !== 'modified' && b.status !== 'inserted') continue;
      const text = normText(S.blocks[b.newIndex!].text);
      expected.add(text);
      if (b.status === 'modified' && decidedBase.has(b.oldIndex!)) continue;
      if (!text) continue;
      if (!mTexts.has(text)) { residue.push(`${who}’s paragraph “${short(text)}” is missing from the merged document.`); continue; }
      confirmed++;
    }
    const sDeletedBase = new Set(dBS.blocks.filter((b) => b.status === 'deleted').map((b) => b.oldIndex!));
    const dOM = diffDocs(O2, M);
    const o2ToBase = new Map<number, number>();
    for (const p of alignBlocks(B, O2)) if (p.a !== null && p.b !== null) o2ToBase.set(p.b, p.a);
    for (const b of dOM.blocks) {
      if (b.status === 'modified' || b.status === 'inserted') {
        const text = normText(M.blocks[b.newIndex!].text);
        if (!text || expected.has(text) || customTexts.has(text)) continue;
        // a paragraph the other side deleted but a person decided to keep
        const kept = [...decidedBase].some((g) => !decidedDelete.has(g) && normText(S.blocks.find((x) => normText(x.text) === text)?.text ?? '\u0000') === text);
        if (kept) continue;
        residue.push(`Unexplained paragraph (compared with ${otherWho}): “${short(text)}”.`);
      } else if (b.status === 'deleted') {
        const text = normText(O2.blocks[b.oldIndex!].text);
        if (!text) continue;
        const g = o2ToBase.get(b.oldIndex!);
        if (g === undefined) { residue.push(`${otherWho}’s new paragraph “${short(text)}” is missing from the merged document.`); continue; }
        if (!sDeletedBase.has(g) && !decidedDelete.has(g) && !decidedBase.has(g)) residue.push(`Paragraph “${short(text)}” disappeared although ${who.toLowerCase()} did not delete it.`);
      }
    }
    return confirmed;
  };
  const fromDraft = side(T, O, 'The draft', 'Main');
  const fromMain = side(O, T, 'Main', 'the draft');
  return { ok: residue.length === 0, confirmed: { fromMain, fromDraft, decisions }, residue: [...new Set(residue)] };
}
