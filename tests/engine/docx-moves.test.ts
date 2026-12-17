/**
 * Paragraphs moved, as record identity (the seventeenth review, must 2): a
 * clause one side moved and the other deleted stays deleted; one the other
 * edited goes to its new place with the edit, unasked; one moved and edited
 * that the other deleted is asked as a move; a paragraph one side rewrote in
 * place that the other edited is asked as two wordings ("rewrote"), never as
 * a deletion with the rewrite kept besides. Then generated: moves, deletions
 * and edits on both sides, every question decided every way, each merged
 * clause once and the check holding.
 */
import { describe, expect, it } from 'vitest';
import { docxEngine } from '../../src/engine/docx/engine';
import { documentParts } from './builders/packages';
import { buildZip } from './builders/zip';

const doc = (texts: readonly string[]): Buffer =>
  buildZip(
    documentParts(
      texts.map((t) => `<w:p><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`).join(''),
    ),
  );

const C = [
  '1. Definitions. In this Agreement the following terms have the meanings set out below.',
  '2. Term. This Agreement starts on the Effective Date and continues for three years.',
  '3. Fees. The Customer shall pay the fees in Schedule 2 within thirty days of invoice.',
  '4. Liability. Neither party limits its liability for death or personal injury caused by negligence.',
  '5. Termination. Either party may terminate this Agreement on ninety days written notice.',
  '6. Governing law. This Agreement is governed by the laws of England and Wales.',
  '7. Notices. Notices must be in writing and delivered by hand or by recorded post.',
  '8. Assignment. Neither party may assign this Agreement without the consent of the other.',
];

const without = (texts: readonly string[], i: number) => texts.filter((_, k) => k !== i);
const toEnd = (texts: readonly string[], i: number) => [...without(texts, i), texts[i]];
const edited = (texts: readonly string[], i: number, text: string) =>
  texts.map((t, k) => (k === i ? text : t));
const GROSS = C[3].replace('negligence', 'gross negligence');

async function merged(main: readonly string[], draft: readonly string[], pick?: string) {
  const files = [doc(C), doc(main), doc(draft)];
  const [b, m, d] = await Promise.all(files.map((file) => docxEngine.parse(file)));
  const first = docxEngine.merge(b, m, d, {});
  const decisions = Object.fromEntries(
    first.conflicts.map((c) => [
      c.id,
      pick !== undefined && c.options?.some((option) => option.key === pick)
        ? pick
        : (c.options?.[0]?.key ?? 'main'),
    ]),
  );
  const result = docxEngine.merge(b, m, d, decisions);
  const written = await result.write({ base: files[0], main: files[1], branch: files[2] });
  const back = await docxEngine.parse(written.buffer);
  return {
    conflicts: first.conflicts,
    texts: back.blocks.map((block) => block.text.trim()).filter(Boolean),
    check: result.selfCheck(back),
  };
}

describe('Word paragraphs moved', () => {
  it('a clause one side moves and the other deletes stays deleted (W1, W2)', async () => {
    for (const [main, draft] of [
      [without(C, 3), toEnd(C, 3)],
      [toEnd(C, 3), without(C, 3)],
    ]) {
      const out = await merged(main, draft);
      expect(out.conflicts).toEqual([]);
      expect(out.texts).toEqual(without(C, 3));
      expect(out.check.residue).toEqual([]);
    }
  });

  it('an edit goes with the move, unasked (W3)', async () => {
    const out = await merged(edited(C, 3, GROSS), toEnd(C, 3));
    expect(out.conflicts).toEqual([]);
    expect(out.texts).toEqual([...without(C, 3), GROSS]);
    expect(out.check.residue).toEqual([]);
  });

  it('a clause moved and edited that the other side deleted is asked as a move (W6)', async () => {
    const draft = [...without(C, 3), GROSS];
    const { conflicts } = await merged(without(C, 3), draft);
    expect(conflicts.map((c) => [c.kind, c.description])).toEqual([
      [
        'paragraph-delete-edit',
        'Main deleted this paragraph, but this draft moved it and edited it.',
      ],
    ]);
    const deleted = await merged(without(C, 3), draft, 'delete');
    expect(deleted.texts).toEqual(without(C, 3));
    expect(deleted.check.residue).toEqual([]);
    const kept = await merged(without(C, 3), draft, 'keep');
    expect(kept.texts).toEqual(draft);
    expect(kept.check.residue).toEqual([]);
  });

  it('both moving it to one place write it once (W5)', async () => {
    const out = await merged(toEnd(C, 3), toEnd(C, 3));
    expect(out.texts).toEqual(toEnd(C, 3));
    expect(out.check.residue).toEqual([]);
  });

  it('one clause moved by both, to different places, is asked though one side reads as a swap (W4)', async () => {
    // Main moves clause 2 to the top, which the alignment reads as clause 1 moving down
    const main = [C[1], ...without(C, 1)];
    const draft = toEnd(C, 1);
    const { conflicts } = await merged(main, draft);
    expect(conflicts.map((c) => [c.kind, c.id])).toEqual([['paragraph', 'paramove|1']]);
    for (const [pick, texts] of [
      ['main', main],
      ['branch', draft],
    ] as const) {
      const out = await merged(main, draft, pick);
      expect(out.texts, pick).toEqual(texts);
      expect(out.check.residue, pick).toEqual([]);
    }
  });

  it('a swap with nothing moved on the other side is no question', async () => {
    const swapped = [C[1], C[0], ...C.slice(2)];
    const out = await merged(swapped, edited(C, 4, `${C[4]} AMENDED`));
    expect(out.conflicts).toEqual([]);
    expect(out.texts).toEqual([C[1], C[0], ...C.slice(2, 4), `${C[4]} AMENDED`, ...C.slice(5)]);
    expect(out.check.residue).toEqual([]);
  });

  it('a rewrite in place the other side edited is asked as two wordings, either way passing', async () => {
    const rewrite = 'SARAH REWROTE THIS CLAUSE ENTIRELY, WITH NOTHING OF THE OLD WORDING.';
    const mainEdit = `${C[4]} MARCUS EDIT`;
    const { conflicts } = await merged(edited(C, 4, rewrite), edited(C, 4, mainEdit));
    expect(conflicts.map((c) => [c.kind, c.id, c.description])).toEqual([
      ['paragraph', 'pararewrite|4|main', 'Main rewrote this paragraph, and this draft edited it.'],
    ]);
    expect(conflicts[0].main?.text).toBe(rewrite);
    expect(conflicts[0].branch?.text).toBe(mainEdit);
    for (const [pick, text] of [
      ['main', rewrite],
      ['branch', mainEdit],
      ['base', C[4]],
    ]) {
      const out = await merged(edited(C, 4, rewrite), edited(C, 4, mainEdit), pick);
      expect(out.texts, pick).toEqual(edited(C, 4, text));
      expect(out.check.residue, pick).toEqual([]);
    }
  });
});

describe('a paragraph added beside one both sides rewrote', () => {
  it('stays, whichever rewrite is chosen (round 17, from Track A)', async () => {
    const ours = 'Clause 3: Main wording for the fees, payable monthly.';
    const theirs = 'Clause 3: draft wording for the fees, payable quarterly.';
    const added = 'A wholly new clause about audit rights, added by Main beside the fees.';
    const main = [...C.slice(0, 2), ours, added, ...C.slice(3)];
    const draft = edited(C, 2, theirs);
    const { conflicts } = await merged(main, draft);
    expect(conflicts.map((c) => c.kind)).toEqual(['paragraph-replace']);
    // the conflict is about the rewrites only
    expect(conflicts[0].main?.text).toBe(ours);
    for (const [pick, text] of [
      ['main', ours],
      ['branch', theirs],
    ]) {
      const out = await merged(main, draft, pick);
      expect(out.texts, pick).toEqual([...C.slice(0, 2), text, added, ...C.slice(3)]);
      expect(out.check.residue, pick).toEqual([]);
    }
  });

  it('added just before the rewrite, stays before it whichever is chosen (Track A, gap 2)', async () => {
    const ours = 'Clause 3: Main wording for the fees, payable monthly.';
    const theirs = 'Clause 3: draft wording for the fees, payable quarterly.';
    const added = 'A wholly new clause about audit rights, added by Main before the fees.';
    const main = [...C.slice(0, 2), added, ours, ...C.slice(3)];
    const draft = edited(C, 2, theirs);
    for (const [pick, text] of [
      ['main', ours],
      ['branch', theirs],
    ]) {
      const out = await merged(main, draft, pick);
      expect(out.texts, pick).toEqual([...C.slice(0, 2), added, text, ...C.slice(3)]);
      expect(out.check.residue, pick).toEqual([]);
    }
  });
});

describe('a paragraph added beside a rewrite, in words like it (gap 1)', () => {
  const ours = 'Clause 3: Main wording for the fees, payable monthly.';
  const theirs = 'Clause 3: draft wording for the fees, payable quarterly.';
  for (const [name, added] of [
    [
      'like the replaced clause',
      '3A. Late fees. The Customer shall pay interest on fees not paid within thirty days.',
    ],
    ['like the draft’s rewrite', 'Clause 3A: Main wording for late fees, payable on demand.'],
  ]) {
    it(`${name}: stays whichever rewrite is chosen, and the question says so`, async () => {
      const main = [...C.slice(0, 2), ours, added, ...C.slice(3)];
      const draft = edited(C, 2, theirs);
      const { conflicts } = await merged(main, draft);
      expect(conflicts.map((c) => c.kind)).toEqual(['paragraph-replace']);
      expect(conflicts[0].main?.text).toBe(ours);
      expect(conflicts[0].description).toContain('is added beside it and stays either way.');
      for (const [pick, text] of [
        ['main', ours],
        ['branch', theirs],
      ]) {
        const out = await merged(main, draft, pick);
        expect(out.texts, pick).toEqual([...C.slice(0, 2), text, added, ...C.slice(3)]);
        expect(out.check.residue, pick).toEqual([]);
      }
    });
  }

  it('a rewrite split in two, mostly the replaced words: both pieces go with Main’s version', async () => {
    const pieces = [
      'Clause 3: Main wording for the fees, payable monthly.',
      'The Customer shall pay within thirty days.',
    ];
    const main = [...C.slice(0, 2), ...pieces, ...C.slice(3)];
    const draft = edited(C, 2, theirs);
    const out = await merged(main, draft, 'branch');
    expect(out.texts).toEqual([...C.slice(0, 2), theirs, ...C.slice(3)]);
    expect(out.check.residue).toEqual([]);
  });
});

/** A small seeded generator, so a failure names its seed. */
function random(seed: number): (n: number) => number {
  let state = seed * 2_654_435_761;
  return (n) => {
    state = (state ^ (state << 13)) >>> 0;
    state = (state ^ (state >>> 17)) >>> 0;
    state = (state ^ (state << 5)) >>> 0;
    return state % n;
  };
}

type Op = 'move' | 'delete' | 'edit' | 'none';
const OPS: Op[] = ['move', 'delete', 'edit', 'none'];

function change(
  texts: string[],
  op: Op,
  at: number,
  pick: (n: number) => number,
  tag: string,
): string[] {
  switch (op) {
    case 'move': {
      const rest = without(texts, at);
      let to = pick(rest.length + 1);
      if (to === at || to === at + 1) to = to === 0 ? rest.length : 0;
      return [...rest.slice(0, to), texts[at], ...rest.slice(to)];
    }
    case 'delete':
      return without(texts, at);
    case 'edit':
      return edited(texts, at, `${texts[at]} (${tag})`);
    case 'none':
      return texts;
  }
}

describe('generated: moves, deletions and edits on both sides', () => {
  it('each clause once unless deleted, a deletion sticks, the check holds whatever is decided', async () => {
    const failures: string[] = [];
    for (let seed = 1; seed <= 150; seed++) {
      const pick = random(seed);
      const at = pick(C.length);
      const [mainOp, draftOp] = [OPS[pick(OPS.length)], OPS[pick(OPS.length)]];
      const main = change([...C], mainOp, at, pick, 'Main');
      const draft = change([...C], draftOp, at, pick, 'draft');
      const label = `seed ${seed}: clause ${at + 1}, Main ${mainOp}, draft ${draftOp}`;
      for (const decide of ['main', 'branch', undefined]) {
        const out = await merged(main, draft, decide);
        if (!out.check.ok) failures.push(`${label} (${decide}): ${out.check.residue.join(' ')}`);
        // every other clause exactly once
        for (const [k, text] of C.entries())
          if (k !== at && out.texts.filter((t) => t === text).length !== 1)
            failures.push(
              `${label} (${decide}): clause ${k + 1} ×${out.texts.filter((t) => t === text).length}`,
            );
        // the clause itself at most once, and gone when deleted unedited by the other
        const copies = out.texts.filter((t) => t.startsWith(C[at].slice(0, 12))).length;
        if (copies > 1) failures.push(`${label} (${decide}): clause ${at + 1} ×${copies}`);
        const deletedSticks =
          (mainOp === 'delete' && draftOp === 'move') ||
          (draftOp === 'delete' && mainOp === 'move');
        if (deletedSticks && copies) failures.push(`${label} (${decide}): deleted clause back`);
      }
    }
    expect(failures).toEqual([]);
  });
});
