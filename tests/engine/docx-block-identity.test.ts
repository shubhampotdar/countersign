/**
 * Move identity for every block, not case by case (the eighteenth review):
 * a table moves as a paragraph does (must 1); a short heading, or a line
 * repeated, moves with the section around it, and one that cannot be told
 * apart is asked (should 6); two clauses joined, or one split, are read as
 * such, and asked where the other side deleted or edited a part (should 7).
 * And `placed` (Track A): the merged blocks each conflict's outcome occupies.
 */
import { describe, expect, it } from 'vitest';
import { docxEngine } from '../../src/engine/docx/engine';
import { documentParts } from './builders/packages';
import { buildZip } from './builders/zip';

/** A block: a paragraph's text, or a table's rows of cell texts. */
type Block = string | { table: string[][] };

const paragraph = (text: string) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

const doc = (blocks: readonly Block[]): Buffer =>
  buildZip(
    documentParts(
      blocks
        .map((block) =>
          typeof block === 'string'
            ? paragraph(block)
            : `<w:tbl>${block.table
                .map(
                  (row) =>
                    `<w:tr>${row.map((cell) => `<w:tc>${paragraph(cell)}</w:tc>`).join('')}</w:tr>`,
                )
                .join('')}</w:tbl>`,
        )
        .join(''),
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

const without = <T>(items: readonly T[], ...at: number[]) =>
  items.filter((_, k) => !at.includes(k));
const edited = <T>(items: readonly T[], at: number, item: T) =>
  items.map((one, k) => (k === at ? item : one));

/** A block as the merged document reads: a paragraph's text, a table's cells joined. */
const textOf = (block: { text: string }) => block.text.replace(/\s+/g, ' ').trim();
const read = (blocks: readonly Block[]) =>
  blocks.map((block) =>
    typeof block === 'string' ? block : block.table.map((row) => row.join(' | ')).join(' '),
  );

/** Merge `main` and `draft` against `base`, every question decided `pick` where it can be, else its first option. */
async function merged(
  base: readonly Block[],
  main: readonly Block[],
  draft: readonly Block[],
  pick?: string,
) {
  const files = [doc(base), doc(main), doc(draft)];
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
    texts: back.blocks.map(textOf).filter(Boolean),
    check: result.selfCheck(back),
  };
}

const TABLE: Block = {
  table: [
    ['Name of organisation', 'Address for notices'],
    ['Acme Widgets Limited', '1 High Street, London'],
  ],
};
const TABLE_MAIN: Block = {
  table: [
    ['Name of organisation', 'Address for notices'],
    ['Acme Widgets Limited', '2 Low Road, Leeds'],
  ],
};
const TABLE_DRAFT: Block = {
  table: [
    ['Name of organisation', 'Address for notices'],
    ['Acme Widgets Limited', '3 Mill Lane, York'],
  ],
};
/** clauses with a table after clause 3 */
const T: Block[] = [...C.slice(0, 3), TABLE, ...C.slice(3)];
const tableToEnd = (blocks: readonly Block[]) => [...without(blocks, 3), blocks[3]];

describe('a table moves as a paragraph does (must 1)', () => {
  it('a table one side moves and the other deletes stays deleted', async () => {
    for (const [main, draft] of [
      [without(T, 3), tableToEnd(T)],
      [tableToEnd(T), without(T, 3)],
    ]) {
      const out = await merged(T, main, draft);
      expect(out.conflicts).toEqual([]);
      expect(out.texts).toEqual(read(without(T, 3)));
      expect(out.check.residue).toEqual([]);
    }
  });

  it('an edit of the table goes with the move, written once', async () => {
    const out = await merged(T, edited(T, 3, TABLE_MAIN), tableToEnd(T));
    expect(out.conflicts).toEqual([]);
    expect(out.texts).toEqual(read([...without(T, 3), TABLE_MAIN]));
    expect(out.check.residue).toEqual([]);
  });

  it('moved and edited, and edited differently by the other side: one question about the table', async () => {
    const main = edited(T, 3, TABLE_MAIN);
    const draft = [...without(T, 3), TABLE_DRAFT];
    const { conflicts } = await merged(T, main, draft);
    expect(conflicts.map((c) => [c.kind, c.id])).toEqual([['paragraph', 'paramoved|3']]);
    for (const [pick, table] of [
      ['main', TABLE_MAIN],
      ['branch', TABLE_DRAFT],
      ['base', TABLE],
    ] as const) {
      const out = await merged(T, main, draft, pick);
      expect(out.texts, pick).toEqual(read([...without(T, 3), table]));
      expect(out.check.residue, pick).toEqual([]);
    }
  });

  it('moved and edited, against a deletion: asked, each option writing what it says', async () => {
    const draft = [...without(T, 3), TABLE_DRAFT];
    const { conflicts } = await merged(T, without(T, 3), draft);
    expect(conflicts.map((c) => [c.kind, c.description])).toEqual([
      [
        'paragraph-delete-edit',
        'Main deleted this paragraph, but this draft moved it and edited it.',
      ],
    ]);
    const deleted = await merged(T, without(T, 3), draft, 'delete');
    expect(deleted.texts).toEqual(read(without(T, 3)));
    expect(deleted.check.residue).toEqual([]);
    const kept = await merged(T, without(T, 3), draft, 'keep');
    expect(kept.texts).toEqual(read(draft));
    expect(kept.check.residue).toEqual([]);
  });
});

describe('a short paragraph moves with its section (should 6)', () => {
  // a section: a short heading and two clauses
  const S = [C[0], C[1], 'Notes:', C[2], C[3], C[4], C[5], C[6], C[7]];
  const section = S.slice(2, 5);
  const gone = without(S, 2, 3, 4);

  it('a section one side deletes and the other moves stays deleted, its heading too', async () => {
    for (const [main, draft] of [
      [gone, [...gone, ...section]],
      [[...gone, ...section], gone],
    ]) {
      const out = await merged(S, main, draft);
      expect(out.conflicts).toEqual([]);
      expect(out.texts).toEqual(gone);
      expect(out.check.residue).toEqual([]);
    }
  });

  it('a short line moved alone is the same line, at any length', async () => {
    const moved = [...without(S, 2), 'Notes:'];
    for (const [main, draft] of [
      [without(S, 2), moved],
      [moved, without(S, 2)],
    ]) {
      const out = await merged(S, main, draft);
      expect(out.conflicts).toEqual([]);
      expect(out.texts).toEqual(without(S, 2));
      expect(out.check.residue).toEqual([]);
    }
  });

  it('a heading repeated in the document is told apart by the clauses that move with it', async () => {
    const base = [C[0], 'Notes:', C[1], C[2], 'Notes:', C[3], C[4], C[5]];
    // the draft moves both sections to the end, the second first; Main deletes the first
    const draft = [C[0], C[2], C[4], C[5], 'Notes:', C[3], 'Notes:', C[1]];
    const main = without(base, 1, 2);
    const out = await merged(base, main, draft);
    expect(out.conflicts).toEqual([]);
    expect(out.texts).toEqual([C[0], C[2], C[4], C[5], 'Notes:', C[3]]);
    expect(out.check.residue).toEqual([]);
  });

  it('a short line that cannot be told apart is asked, each option writing what it says', async () => {
    const base = [C[0], 'Notes:', C[1], C[2], 'Notes:', C[3], C[4], C[5]];
    // the draft takes both headings out and puts two at the end, with no clause that moved beside them
    const draft = [...without(base, 1, 4), 'Notes:', 'Notes:'];
    const main = without(base, 1);
    const { conflicts } = await merged(base, main, draft);
    expect(conflicts.map((c) => [c.kind, c.id])).toEqual([['paragraph-delete-edit', 'paradel|1']]);
    expect(conflicts[0].description).toBe(
      'Main deleted this paragraph, and this draft has its wording at 2 other places: whether the draft moved it there cannot be told.',
    );
    const deleted = await merged(base, main, draft, 'delete');
    expect(deleted.texts).toEqual(without(base, 1, 4));
    expect(deleted.check.residue).toEqual([]);
    const kept = await merged(base, main, draft, 'keep');
    expect(kept.texts).toEqual(draft);
    expect(kept.check.residue).toEqual([]);
  });
});

describe('clauses joined or split (should 7)', () => {
  const joined = `${C[2]} ${C[3]}`;
  const join = [...C.slice(0, 2), joined, ...C.slice(4)];

  it('a join the other side left alone is taken, unasked', async () => {
    const out = await merged(C, C, join);
    expect(out.conflicts).toEqual([]);
    expect(out.texts).toEqual(join);
    expect(out.check.residue).toEqual([]);
  });

  for (const deleted of [3, 2]) {
    it(`a join against a deletion of clause ${deleted + 1} is asked as one block, either way written as it says`, async () => {
      const main = without(C, deleted);
      for (const [mainSide, draftSide, joiner] of [
        [main, join, 'draft'],
        [join, main, 'Main'],
      ] as const) {
        const { conflicts } = await merged(C, mainSide, draftSide);
        expect(conflicts.map((c) => [c.kind, c.id])).toEqual([
          ['paragraph-replace', 'parajoin|2|4'],
        ]);
        expect(conflicts[0].description).toBe(
          joiner === 'draft'
            ? 'Main deleted one of them, and this draft joined these paragraphs into one. Only one version can stay.'
            : 'Main joined these paragraphs into one, and this draft deleted one of them. Only one version can stay.',
        );
        for (const pick of ['main', 'branch']) {
          const out = await merged(C, mainSide, draftSide, pick);
          const joinerWins = (pick === 'branch') === (joiner === 'draft');
          expect(out.texts, `${joiner} joins, ${pick}`).toEqual(joinerWins ? join : main);
          expect(out.check.residue, pick).toEqual([]);
        }
      }
    });
  }

  it('a split the other side left alone is taken; against a deletion it is asked', async () => {
    const [first, second] = ['3. Fees.', C[2].slice(9)];
    const split = [...C.slice(0, 2), first, second, ...C.slice(3)];
    const alone = await merged(C, C, split);
    expect(alone.conflicts).toEqual([]);
    expect(alone.texts).toEqual(split);
    const { conflicts } = await merged(C, without(C, 2), split);
    expect(conflicts.map((c) => [c.kind, c.id])).toEqual([['paragraph-replace', 'parasplit|2|3']]);
    for (const [pick, texts] of [
      ['main', without(C, 2)],
      ['branch', split],
    ] as const) {
      const out = await merged(C, without(C, 2), split, pick);
      expect(out.texts, pick).toEqual(texts);
      expect(out.check.residue, pick).toEqual([]);
    }
  });
});

describe('placed: the merged blocks each conflict occupies (Track A)', () => {
  const ours = C[0].replace('Definitions', 'Meanings');
  const theirs = C[0].replace('Definitions', 'Glossary');
  const rewrite = 'SARAH REWROTE THIS CLAUSE ENTIRELY, WITH NOTHING OF THE OLD WORDING.';
  const draftC2 = `${C[2]} DRAFT EDIT`;
  const draftC3 = `${C[3]} DRAFT EDIT`;
  const mainC5 = C[5].replace('England and Wales', 'Scotland');
  const joined = `${C[4]} ${C[5]}`;
  // edit against edit (0), delete against edit (2), a rewrite against an edit (3), a join against an edit (4, 5)
  const main = without(edited(edited(edited(C, 0, ours), 3, rewrite), 5, mainC5), 2);
  const draft = [theirs, C[1], draftC2, draftC3, joined, C[6], C[7]];
  /** what each question's options write */
  const written: Record<string, Record<string, string[]>> = {
    'para|0': { main: [ours], branch: [theirs], base: [C[0]] },
    'paradel|2': { delete: [], keep: [draftC2] },
    'pararewrite|3|main': { main: [rewrite], branch: [draftC3], base: [C[3]] },
    'parajoin|4|6': { main: [C[4], mainC5], branch: [joined] },
  };

  it('lists, for each decision, exactly the blocks that conflict wrote', async () => {
    const files = [doc(C), doc(main), doc(draft)];
    const [b, m, d] = await Promise.all(files.map((file) => docxEngine.parse(file)));
    const first = docxEngine.merge(b, m, d, {}) as ReturnType<typeof docxEngine.merge> & {
      placed: Record<string, number[]>;
    };
    expect(first.conflicts.map((c) => c.id).toSorted()).toEqual(Object.keys(written).toSorted());
    // undecided: Main's version stands in
    const standIn = (id: string) => written[id][id === 'paradel|2' ? 'delete' : 'main'];
    for (const id of Object.keys(written))
      expect(
        first.placed[id].map((at) => textOf(first.model.blocks[at])),
        id,
      ).toEqual(standIn(id));
    for (let option = 0; option < 3; option++) {
      const decisions = Object.fromEntries(
        first.conflicts.map((c) => [c.id, (c.options[option] ?? c.options[0]).key]),
      );
      const result = docxEngine.merge(b, m, d, decisions) as typeof first;
      expect(result.unresolved).toEqual([]);
      expect(Object.keys(result.placed).toSorted()).toEqual(Object.keys(written).toSorted());
      for (const [id, key] of Object.entries(decisions))
        expect(
          result.placed[id].map((at) => textOf(result.model.blocks[at])),
          `${id} ${key}`,
        ).toEqual(written[id][key]);
      const out = await result.write({ base: files[0], main: files[1], branch: files[2] });
      expect(
        result.selfCheck(await docxEngine.parse(out.buffer)).residue,
        `option ${option}`,
      ).toEqual([]);
    }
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

type Op = 'join' | 'split' | 'move' | 'delete' | 'edit' | 'none';
const OPS: Op[] = ['join', 'split', 'move', 'delete', 'edit', 'none'];

/** One side's change of clause `at` (a join takes the clause after it too). */
function change(texts: string[], op: Op, at: number, pick: (n: number) => number, tag: string) {
  switch (op) {
    case 'join':
      return at + 1 < texts.length
        ? [...texts.slice(0, at), `${texts[at]} ${texts[at + 1]}`, ...texts.slice(at + 2)]
        : texts;
    case 'split': {
      const cut = texts[at].indexOf('. ') + 1;
      return [
        ...texts.slice(0, at),
        texts[at].slice(0, cut),
        texts[at].slice(cut + 1),
        ...texts.slice(at + 1),
      ];
    }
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

describe('generated: joins, splits, moves, deletions and edits on both sides', () => {
  it('no clause twice, the check holding, whatever is decided', async () => {
    const failures: string[] = [];
    for (let seed = 1; seed <= 120; seed++) {
      const pick = random(seed);
      const at = pick(C.length - 1);
      const [mainOp, draftOp] = [OPS[pick(OPS.length)], OPS[pick(OPS.length)]];
      const main = change([...C], mainOp, at + pick(2), pick, 'Main');
      const draft = change([...C], draftOp, at, pick, 'draft');
      const label = `seed ${seed}: clause ${at + 1}, Main ${mainOp}, draft ${draftOp}`;
      for (const decide of ['main', 'branch', 'delete', 'keep', undefined]) {
        const out = await merged(C, main, draft, decide);
        if (!out.check.ok) failures.push(`${label} (${decide}): ${out.check.residue.join(' ')}`);
        const all = out.texts.join('\n');
        for (const [k, text] of C.entries()) {
          const head = text.slice(0, text.indexOf('. ', 3));
          const copies = all.split(head).length - 1;
          if (copies > 1) failures.push(`${label} (${decide}): clause ${k + 1} ×${copies}`);
        }
      }
    }
    expect(failures).toEqual([]);
  }, 60_000);
});
