/**
 * Paragraph-level three-way merge of documents.
 *  - a paragraph changed on one side only: take that side;
 *  - changed on both sides differently: conflict (keep Main / use draft /
 *    revert / type the final wording);
 *  - deleted on one side and edited on the other: conflict (delete / keep);
 *  - paragraphs inserted by both sides at the same place: both kept (Main's
 *    first), identical insertions collapse.
 */
import type { MergeConflict, Resolutions } from '../xlsx/merge';
import { alignBlocks, normText, sectionLabels, wordSegments } from './diff';
import type { DocBlock, DocModel } from './parse';

export interface DocOrigin {
  side: 'main' | 'branch' | 'base';
  index: number;
  /** replacement text typed while resolving a conflict */
  customText?: string;
}

export interface DocMergeResult {
  origins: DocOrigin[];
  model: DocModel;
  conflicts: MergeConflict[];
  unresolved: MergeConflict[];
  stats: { fromMain: number; fromBranch: number; both: number; inserted: number; deleted: number };
}

const sig = (b: DocBlock | undefined) => (b ? `${b.kind}|${b.style ?? ''}|${normText(b.text)}` : '∅');

export function mergeDocs(base: DocModel, main: DocModel, branch: DocModel, resolutions: Resolutions = {}): DocMergeResult {
  const conflicts: MergeConflict[] = [];
  const resolve = (c: MergeConflict, fallback: string) => {
    const r = resolutions[c.id];
    if (r !== undefined) c.resolution = r;
    conflicts.push(c);
    return r ?? fallback;
  };
  const analyse = (pairs: ReturnType<typeof alignBlocks>) => {
    const toSide = new Array<number>(base.blocks.length).fill(-1);
    const inserted = new Map<number, number[]>();
    let next = base.blocks.length;
    for (let i = pairs.length - 1; i >= 0; i--) {
      const p = pairs[i];
      if (p.a !== null) { next = p.a; if (p.b !== null) toSide[p.a] = p.b; }
      else if (p.b !== null) { const l = inserted.get(next) ?? []; l.unshift(p.b); inserted.set(next, l); }
    }
    return { toSide, inserted };
  };
  const am = analyse(alignBlocks(base, main)), at = analyse(alignBlocks(base, branch));
  const secBase = sectionLabels(base);
  const stats = { fromMain: 0, fromBranch: 0, both: 0, inserted: 0, deleted: 0 };
  const origins: DocOrigin[] = [];
  const excerpt = (b?: DocBlock) => (b ? normText(b.text) : '');

  for (let g = 0; g <= base.blocks.length; g++) {
    const insM = am.inserted.get(g) ?? [], insT = at.inserted.get(g) ?? [];
    const usedT = new Set<number>();
    for (const mi of insM) {
      const twin = insT.find((ti) => !usedT.has(ti) && sig(branch.blocks[ti]) === sig(main.blocks[mi]));
      if (twin !== undefined) usedT.add(twin);
      origins.push({ side: 'main', index: mi });
      stats.inserted++;
    }
    for (const ti of insT) if (!usedT.has(ti)) { origins.push({ side: 'branch', index: ti }); stats.inserted++; }
    if (g === base.blocks.length) break;

    const b = base.blocks[g];
    const mi = am.toSide[g], ti = at.toSide[g];
    const m = mi >= 0 ? main.blocks[mi] : undefined, t = ti >= 0 ? branch.blocks[ti] : undefined;
    const where = secBase[g] ? `${secBase[g]}` : `Paragraph ${g + 1}`;
    if (!m && !t) { stats.deleted++; continue; }
    if (!m || !t) {
      const deletedBy = !m ? 'main' : 'branch';
      const other = deletedBy === 'main' ? t! : m!;
      if (sig(other) === sig(b)) { stats.deleted++; continue; }
      const choice = resolve({
        id: `paradel|${g}`, kind: 'paragraph-delete-edit', sheet: 'Document', location: `Paragraph ${g + 1} (at the starting point)`, label: where,
        description: `${deletedBy === 'main' ? 'Main' : 'This draft'} deleted this paragraph, but ${deletedBy === 'main' ? 'this draft' : 'Main'} edited it.`,
        base: { exists: true, text: excerpt(b) },
        main: m ? { exists: true, text: excerpt(m), detail: JSON.stringify(wordSegments(b.text, m.text)) } : { exists: false, text: 'Paragraph deleted' },
        branch: t ? { exists: true, text: excerpt(t), detail: JSON.stringify(wordSegments(b.text, t.text)) } : { exists: false, text: 'Paragraph deleted' },
        options: [{ key: 'delete', label: 'Delete the paragraph' }, { key: 'keep', label: `Keep it with ${deletedBy === 'main' ? 'the draft' : 'Main'}’s edits` }],
        allowCustom: false,
      } as unknown as MergeConflict, 'delete');
      if (choice === 'keep') origins.push(m ? { side: 'main', index: mi } : { side: 'branch', index: ti });
      else stats.deleted++;
      continue;
    }
    const eqMB = sig(m) === sig(b), eqTB = sig(t) === sig(b);
    if (eqMB && eqTB) { origins.push({ side: 'main', index: mi }); continue; }
    if (eqMB) { origins.push({ side: 'branch', index: ti }); stats.fromBranch++; continue; }
    if (eqTB) { origins.push({ side: 'main', index: mi }); stats.fromMain++; continue; }
    if (sig(m) === sig(t)) { origins.push({ side: 'main', index: mi }); stats.both++; continue; }
    const choice = resolve({
      id: `para|${g}`, kind: 'paragraph', sheet: 'Document', location: `Paragraph ${mi + 1}`, label: where,
      description: 'Both Main and this draft changed this paragraph differently.',
      base: { exists: true, text: b.text },
      main: { exists: true, text: m.text, detail: JSON.stringify(wordSegments(b.text, m.text)) },
      branch: { exists: true, text: t.text, detail: JSON.stringify(wordSegments(b.text, t.text)) },
      options: [
        { key: 'main', label: 'Keep Main' },
        { key: 'branch', label: 'Use the draft' },
        { key: 'base', label: 'Revert to the starting point' },
      ],
      allowCustom: true,
    } as unknown as MergeConflict, 'main');
    if (choice === 'branch') origins.push({ side: 'branch', index: ti });
    else if (choice === 'base') origins.push({ side: 'base', index: g });
    else if (choice.startsWith('custom:')) origins.push({ side: 'main', index: mi, customText: choice.slice(7) });
    else origins.push({ side: 'main', index: mi });
  }

  const pick = (o: DocOrigin, i: number): DocBlock => {
    const src = (o.side === 'main' ? main : o.side === 'branch' ? branch : base).blocks[o.index];
    return { ...src, index: i, text: o.customText ?? src.text, runs: o.customText !== undefined ? [{ text: o.customText }] : src.runs };
  };
  return {
    origins, model: { blocks: origins.map(pick) }, conflicts,
    unresolved: conflicts.filter((c) => c.resolution === undefined), stats,
  };
}
