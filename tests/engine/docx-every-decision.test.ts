/**
 * Every kind of paragraph conflict, decided by every option it offers, on a
 * real document, passes the merged file's self-check. Deciding a paragraph
 * both sides rewrote whole (a paragraph-replace: each side's rewrite reads as
 * a deletion and an insertion) was refused either way, "Unexplained
 * paragraph", so no document with such a conflict could be merged (found by
 * Track A pinning document rebases; in committed code since the replace
 * conflict was added).
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { must } from '../../src/engine/common/must';
import { docxEngine } from '../../src/engine/docx/engine';
import { parseDocx } from '../../src/engine/docx/parse';
import { applyParagraphEdits, type ParagraphEdit } from '../../src/engine/docx/write';
import type { MergeConflict } from '../../src/engine/types';

const LEASE = readFileSync(join(__dirname, '../../examples/Office Lease - as sent to tenant.docx'));

/** The lease's paragraphs long enough to be clauses, by index. */
async function clauses(): Promise<number[]> {
  const { blocks } = await parseDocx(LEASE);
  return blocks.flatMap((block, i) =>
    block.kind === 'p' && block.text.trim().length > 30 ? [i] : [],
  );
}

/** The merge of these edits decided by `pick` (an option of each conflict), written, read back and checked. */
async function decided(
  mainEdits: ParagraphEdit[],
  draftEdits: ParagraphEdit[],
  pick: (conflict: MergeConflict) => string,
) {
  const [main, draft] = await Promise.all([
    applyParagraphEdits(LEASE, mainEdits),
    applyParagraphEdits(LEASE, draftEdits),
  ]);
  const [b, m, d] = await Promise.all([LEASE, main, draft].map((file) => docxEngine.parse(file)));
  const { conflicts } = docxEngine.merge(b, m, d, {});
  const result = docxEngine.merge(
    b,
    m,
    d,
    Object.fromEntries(conflicts.map((c) => [c.id, pick(c)])),
  );
  const written = await result.write({ base: LEASE, main, branch: draft });
  const check = await result.selfCheck(await docxEngine.parse(written.buffer));
  return { conflicts, check };
}

/** Each scenario: the edits of each side, given the lease's clause paragraphs, and the conflict kind it raises. */
const SCENARIOS: Array<{
  name: string;
  kind: MergeConflict['kind'];
  /** the conflict id's first part, where the kind alone does not tell the conflict */
  id?: string;
  edits: (at: number[]) => { main: ParagraphEdit[]; draft: ParagraphEdit[] };
}> = [
  {
    // a few words changed on each side: one paragraph edited two ways
    name: 'edited two ways',
    kind: 'paragraph',
    edits: (at) => ({
      main: [{ index: at[3], text: '' }],
      draft: [{ index: at[3], text: '' }],
    }),
  },
  {
    // rewritten whole on both sides, two paragraphs, with the draft's own rewrites elsewhere besides
    name: 'replaced two ways',
    kind: 'paragraph-replace',
    edits: (at) => ({
      main: [at[2], at[4]].map((index) => ({
        index,
        text: `Clause ${index}: version N's wording.`,
      })),
      draft: [at[2], at[4], at[6], at[8]].map((index) => ({
        index,
        text: `Clause ${index}: our wording.`,
      })),
    }),
  },
  {
    name: 'deleted and edited',
    kind: 'paragraph-delete-edit',
    edits: (at) => ({
      main: [{ index: at[5], text: '', op: 'delete' }],
      draft: [{ index: at[5], text: '' }],
    }),
  },
  {
    // Main rewrites a clause whole where it stands; the draft adds words to it (must 2)
    name: 'rewritten and edited',
    kind: 'paragraph',
    edits: (at) => ({
      main: [{ index: at[7], text: 'Main put entirely new wording in this place, nothing kept.' }],
      draft: [{ index: at[7], text: '' }],
    }),
  },
  {
    // the draft moves a clause to after another, edited; Main deletes it (must 2)
    name: 'moved and edited, and deleted',
    kind: 'paragraph-delete-edit',
    edits: (at) => ({
      main: [{ index: at[1], text: '', op: 'delete' }],
      draft: [
        { index: at[9], text: '\u0000moved', op: 'insertAfter' },
        { index: at[1], text: '', op: 'delete' },
      ],
    }),
  },
  {
    // Main moves a clause after another and edits it; the draft edits it where it stands (the
    // fourteenth web look, must 3: "Revert" and a typed wording were refused)
    name: 'moved and edited, and edited',
    kind: 'paragraph',
    id: 'paramoved',
    edits: (at) => ({
      main: [
        { index: at[9], text: '\u0000moved', op: 'insertAfter' },
        { index: at[1], text: '', op: 'delete' },
      ],
      draft: [{ index: at[1], text: '' }],
    }),
  },
  {
    // both sides move the same clause, to different places
    name: 'moved two ways',
    kind: 'paragraph',
    id: 'paramove',
    edits: (at) => ({
      main: [
        { index: at[9], text: '\u0000same', op: 'insertAfter' },
        { index: at[2], text: '', op: 'delete' },
      ],
      draft: [
        { index: at[11], text: '\u0000same', op: 'insertAfter' },
        { index: at[2], text: '', op: 'delete' },
      ],
    }),
  },
];

describe('every paragraph conflict kind, decided by every option, on the lease', async () => {
  const at = await clauses();
  const { blocks } = await parseDocx(LEASE);
  /** A clause with words added at its end, so it reads as the same paragraph edited. */
  const extended = (index: number, words: string): string => `${blocks[index].text} ${words}`;

  // fill the small edits: words added, a different few on each side
  const fill = (list: ParagraphEdit[], words: string) =>
    list.map((edit) => {
      // a clause moved after `index`, edited: the one the list deletes
      if (edit.text === '\u0000moved') {
        const from = must(
          list.find((one) => one.op === 'delete'),
          'a move deletes the clause it moves',
        ).index;
        return { ...edit, text: extended(from, words) };
      }
      // a clause moved as it was
      if (edit.text === '\u0000same') {
        const from = must(
          list.find((one) => one.op === 'delete'),
          'a move deletes the clause it moves',
        ).index;
        return { ...edit, text: blocks[from].text };
      }
      return edit.op !== 'delete' && edit.text === ''
        ? { ...edit, text: extended(edit.index, words) }
        : edit;
    });

  it.each(SCENARIOS)('$name', async ({ kind, id, edits }) => {
    const { main, draft } = edits(at);
    const [mainEdits, draftEdits] = [fill(main, 'as Main says'), fill(draft, 'as the draft says')];
    const first = await decided(
      mainEdits,
      draftEdits,
      (conflict) => conflict.options?.[0]?.key ?? 'main',
    );
    expect(first.conflicts.map((conflict) => conflict.kind)).toContain(kind);
    if (id) expect(first.conflicts.map((conflict) => conflict.id.split('|')[0])).toContain(id);
    const options = [
      ...new Set(
        first.conflicts.flatMap((conflict) => (conflict.options ?? []).map((option) => option.key)),
      ),
    ];
    expect(options.length).toBeGreaterThan(1);
    // a typed wording wherever one may be typed: every option offered must merge
    if (first.conflicts.some((conflict) => conflict.allowCustom))
      options.push('custom:A wording a person typed for this clause.');
    for (const key of options) {
      const out = await decided(mainEdits, draftEdits, (conflict) =>
        conflict.options?.some((option) => option.key === key) ||
        (key.startsWith('custom:') && conflict.allowCustom)
          ? key
          : (conflict.options?.[0]?.key ?? key),
      );
      expect(out.check.residue, `${kind} decided ${key}`).toEqual([]);
      expect(out.check.ok).toBe(true);
    }
  });
});
