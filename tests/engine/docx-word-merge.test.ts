/**
 * Two edits to one paragraph, combined word by word (diff plan E7): where
 * Main and the draft changed words apart, with a word neither changed
 * between them, the merged paragraph holds both, laid on Main's runs so its
 * formatting, notes and bookmarks stay; the merge says which paragraphs it
 * combined. Words side by side, the same words, or two insertions at one
 * place are still asked. A workspace can turn it off.
 */
import { describe, expect, it } from 'vitest';
import { docxEngine } from '../../src/engine/docx/engine';
import { combineWords } from '../../src/engine/docx/word-merge';
import { documentParts } from './builders/packages';
import { buildZip } from './builders/zip';

const run = (text: string, bold = false) =>
  `<w:r>${bold ? '<w:rPr><w:b/></w:rPr>' : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const paragraph = (inner: string) => `<w:p>${inner}</w:p>`;
const doc = (paragraphs: readonly string[]): Buffer => buildZip(documentParts(paragraphs.join('')));
const plain = (text: string) => paragraph(run(text));

async function merge(
  base: readonly string[],
  main: readonly string[],
  draft: readonly string[],
  options?: { combineWords?: boolean },
) {
  const files = [doc(base), doc(main), doc(draft)];
  const [b, m, d] = await Promise.all(files.map((file) => docxEngine.parse(file)));
  const result = docxEngine.merge(b, m, d, {}, options);
  const written = await result.write({ base: files[0], main: files[1], branch: files[2] });
  const back = await docxEngine.parse(written.buffer);
  return {
    result,
    back,
    texts: back.blocks.map((block) => block.text),
    check: result.selfCheck(back),
    notices: written.notices,
  };
}

/** A paragraph with a bookmark around "monthly". */
const marked = (first: string, last: string) =>
  paragraph(
    `${run(`${first} pay the rent `)}<w:bookmarkStart w:id="1" w:name="Rent"/>${run('monthly')}<w:bookmarkEnd w:id="1"/>${run(` in advance to the ${last}.`)}`,
  );

describe('combineWords', () => {
  const base = 'The tenant shall pay the rent monthly in advance to the landlord.';
  it('combines edits with a word between them, and places the draft’s in Main’s text', () => {
    const main = 'The tenant must pay the rent monthly in advance to the landlord.';
    const draft = 'The tenant shall pay the rent quarterly in advance to the owner.';
    const out = combineWords(base, main, draft);
    expect(out?.text).toBe('The tenant must pay the rent quarterly in advance to the owner.');
    // Main replaced "shall" (5) with "must" (4): the draft’s places are one character earlier than in the starting point
    expect(out?.edits).toEqual([
      { from: 29, to: 36, text: 'quarterly' },
      { from: 55, to: 64, text: 'owner.' },
    ]);
  });
  it('asks where the edits touch, overlap, or insert at one place', () => {
    // side by side: "shall" and "pay"
    expect(
      combineWords(base, base.replace('shall', 'must'), base.replace('pay', 'remit')),
    ).toBeUndefined();
    // the same word, differently
    expect(
      combineWords(base, base.replace('monthly', 'weekly'), base.replace('monthly', 'yearly')),
    ).toBeUndefined();
    // two insertions at one place
    expect(
      combineWords(
        base,
        base.replace('rent ', 'rent and rates '),
        base.replace('rent ', 'rent due '),
      ),
    ).toBeUndefined();
    // one side unchanged: nothing to combine
    expect(combineWords(base, base, base.replace('rent', 'fee'))).toBeUndefined();
  });
  it('generated: edits apart give the starting point with both sides’ words, edits close give nothing', () => {
    const words = Array.from({ length: 24 }, (_, i) => `w${i}`);
    let seed = 7;
    const next = (n: number) => {
      seed = (seed * 1_103_515_245 + 12_345) % 2_147_483_648;
      return seed % n;
    };
    for (let round = 0; round < 500; round++) {
      const ours = new Set<number>();
      const theirs = new Set<number>();
      for (let k = 0; k < 1 + next(3); k++) ours.add(next(words.length));
      for (let k = 0; k < 1 + next(3); k++) theirs.add(next(words.length));
      const main = words.map((word, i) => (ours.has(i) ? `M${i}` : word));
      const draft = words.map((word, i) => (theirs.has(i) ? `D${i}` : word));
      const close = [...ours].some((i) => theirs.has(i) || theirs.has(i - 1) || theirs.has(i + 1));
      const out = combineWords(words.join(' '), main.join(' '), draft.join(' '));
      if (close) expect(out, `round ${round}`).toBeUndefined();
      else
        expect(out?.text, `round ${round}`).toBe(
          words
            .map((word, i) => (ours.has(i) ? `M${i}` : theirs.has(i) ? `D${i}` : word))
            .join(' '),
        );
    }
  });
});

describe('a paragraph both sides reworded, in words apart', () => {
  const base = [
    plain('1. Definitions apply throughout this Agreement.'),
    paragraph(
      `${run('The tenant shall pay ')}${run('the rent', true)}${run(' monthly in advance to the landlord.')}`,
    ),
    plain('3. Notices must be in writing.'),
  ];
  const main = [
    base[0],
    paragraph(
      `${run('The tenant must pay ')}${run('the rent', true)}${run(' monthly in advance to the landlord.')}`,
    ),
    base[2],
  ];
  const draft = [
    base[0],
    paragraph(
      `${run('The tenant shall pay ')}${run('the rent', true)}${run(' quarterly in advance to the landlord.')}`,
    ),
    base[2],
  ];

  it('holds both edits, keeps Main’s bold words, says so, and passes the check', async () => {
    const out = await merge(base, main, draft);
    expect(out.result.conflicts).toEqual([]);
    expect(out.texts[1]).toBe('The tenant must pay the rent quarterly in advance to the landlord.');
    expect(out.back.blocks[1].runs?.filter((r) => r.b).map((r) => r.text)).toEqual(['the rent']);
    expect(out.check.residue).toEqual([]);
    expect(out.notices.join(' ')).toContain(
      'One paragraph holds both Main’s edit and the draft’s, which changed different words: “The tenant must pay the rent quarterly in advance to the …”. Read it through before merging.',
    );
  });

  it('is asked when the workspace turns it off', async () => {
    const out = await merge(base, main, draft, { combineWords: false });
    expect(out.result.conflicts.map((c) => c.kind)).toEqual(['paragraph']);
  });

  it('is asked when the draft also changed the paragraph’s formatting', async () => {
    const bolded = [
      base[0],
      paragraph(
        `${run('The tenant shall pay ')}${run('the rent', true)}${run(' quarterly in advance to the landlord.', true)}`,
      ),
      base[2],
    ];
    const out = await merge(base, main, bolded);
    expect(out.result.conflicts.map((c) => c.kind)).toEqual(['paragraph']);
  });

  it('keeps a bookmark between the edits where it stood', async () => {
    const out = await merge(
      [base[0], marked('The tenant shall', 'landlord'), base[2]],
      [base[0], marked('The tenant must', 'landlord'), base[2]],
      [base[0], marked('The tenant shall', 'owner'), base[2]],
    );
    expect(out.result.conflicts).toEqual([]);
    expect(out.texts[1]).toBe('The tenant must pay the rent monthly in advance to the owner.');
    expect(out.check.residue).toEqual([]);
  });
});
