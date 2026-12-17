/**
 * Two edits to one paragraph, combined word by word (diff plan E7): where
 * Main and the draft changed different sentences, the merged paragraph
 * holds both, laid on Main's runs so its formatting, notes and bookmarks
 * stay; the merge says which paragraphs it combined. Two edits in one
 * sentence are asked, however far apart their words (the nineteenth review,
 * should 5: "may not sublicense" and "to any Affiliate" made a clause
 * neither side wrote); so are words side by side, the same words, or two
 * insertions at one place. A workspace can turn it off.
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

/** The merge's combined paragraphs: an extra property of the Word engine's result (docx/engine.ts), not in EngineMergeResult yet. */
const combinedOf = (result: unknown) =>
  (result as { combined?: Array<{ block: number; text: string }> }).combined;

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
    `${run(`${first} pay the rent `)}<w:bookmarkStart w:id="1" w:name="Rent"/>${run('monthly')}<w:bookmarkEnd w:id="1"/>${run(`. Payment is due in advance to the ${last}.`)}`,
  );

/** The generated paragraph: six sentences of four words; a full stop after every fourth. */
const stop = (i: number) => (i % 4 === 3 ? '.' : '');
/** The generated paragraph's sentence of word `i`. */
const sentence = (i: number) => Math.floor(i / 4);

describe('combineWords', () => {
  const base = 'The tenant shall pay the rent monthly. Payment is due in advance to the landlord.';
  it('combines edits in different sentences, and places the draft’s in Main’s text', () => {
    const main = 'The tenant must pay the rent monthly. Payment is due in advance to the landlord.';
    const draft = 'The tenant shall pay the rent monthly. Payment is due in arrears to the owner.';
    const out = combineWords(base, main, draft);
    expect(out?.text).toBe(
      'The tenant must pay the rent monthly. Payment is due in arrears to the owner.',
    );
    // Main replaced "shall" (5) with "must" (4): the draft’s places are one character earlier than in the starting point
    const at = (word: string) => main.indexOf(word);
    expect(out?.edits).toEqual([
      { from: at('advance'), to: at('advance') + 7, text: 'arrears' },
      { from: at('landlord.'), to: at('landlord.') + 9, text: 'owner.' },
    ]);
  });
  it('asks where the two edits are in one sentence, however far apart their words', () => {
    const one = 'The tenant shall pay the rent monthly in advance to the landlord.';
    expect(
      combineWords(
        one,
        one.replace('shall', 'must'),
        one.replace('monthly', 'quarterly').replace('landlord', 'owner'),
      ),
    ).toBeUndefined();
    // the review's case: a negation on one side and a change of scope on the other
    const licence = 'The Licensee may sublicense the Software to any person.';
    expect(
      combineWords(
        licence,
        licence.replace('may', 'may not'),
        licence.replace('person', 'Affiliate'),
      ),
    ).toBeUndefined();
    // a full stop after a title or an initial ends no sentence
    const titled = 'Mr. Smith shall pay the rent monthly. Notices go to the landlord.';
    expect(
      combineWords(titled, titled.replace('Smith', 'Jones'), titled.replace('monthly.', 'weekly.')),
    ).toBeUndefined();
    // a sentence's end taken away joins the two sentences: asked
    expect(
      combineWords(
        base,
        base.replace('monthly. Payment is', 'monthly, payment being'),
        base.replace('landlord', 'owner'),
      ),
    ).toBeUndefined();
    // words added at a sentence's start belong to it
    expect(
      combineWords(
        base,
        base.replace('Payment is', 'In any case payment is'),
        base.replace('landlord', 'owner'),
      ),
    ).toBeUndefined();
  });
  it('a whole sentence inserted or deleted touches no other sentence', () => {
    expect(
      combineWords(
        base,
        base.replace('monthly. ', 'monthly. VAT is added. '),
        base.replace('shall', 'must'),
      )?.text,
    ).toBe(
      'The tenant must pay the rent monthly. VAT is added. Payment is due in advance to the landlord.',
    );
    expect(
      combineWords(
        base,
        base.replace('Payment is due in advance to the landlord.', '').trimEnd(),
        base.replace('shall', 'must'),
      )?.text,
    ).toBe('The tenant must pay the rent monthly.');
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
  it('generated: edits in different sentences give the starting point with both sides’ words, edits close give nothing', () => {
    // capitals: a stop ends a sentence only before one
    const words = Array.from({ length: 24 }, (_, i) => `W${i}${stop(i)}`);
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
      const main = words.map((word, i) => (ours.has(i) ? `M${i}${stop(i)}` : word));
      const draft = words.map((word, i) => (theirs.has(i) ? `D${i}${stop(i)}` : word));
      const close = [...ours].some((i) =>
        [...theirs].some((j) => sentence(i) === sentence(j) || Math.abs(i - j) <= 1),
      );
      const out = combineWords(words.join(' '), main.join(' '), draft.join(' '));
      if (close) expect(out, `round ${round}`).toBeUndefined();
      else
        expect(out?.text, `round ${round}`).toBe(
          words
            .map((word, i) =>
              ours.has(i) ? `M${i}${stop(i)}` : theirs.has(i) ? `D${i}${stop(i)}` : word,
            )
            .join(' '),
        );
    }
  });
});

// the twentieth review, should: a stop ends a sentence only before a capital, a quote or a bracket, and
// never after an abbreviation or a dotted run
describe('a stop inside a sentence does not split it', () => {
  it.each([
    [
      'p.m.',
      'The Licensee may sublicense the Software before 5 p.m. on 1 June to any person.',
      'The Licensee may not sublicense the Software before 5 p.m. on 1 June to any person.',
      'The Licensee may sublicense the Software before 5 p.m. on 1 June to any Affiliate.',
    ],
    [
      'U.K.',
      'The Supplier may store Personal Data in the U.K. and the EEA with consent.',
      'The Supplier may not store Personal Data in the U.K. and the EEA with consent.',
      'The Supplier may store Personal Data in the U.K. and the EEA without consent.',
    ],
    [
      'a.m.',
      'The Fee of GBP 1,000 is due at 9 a.m. on the first day of each month.',
      'The Fee of GBP 12,000 is due at 9 a.m. on the first day of each month.',
      'The Fee of GBP 1,000 is due at 9 a.m. on the first day of each year.',
    ],
    [
      'Sch.',
      'The Buyer shall comply with Sch. 2 and shall pay the Price within 30 days.',
      'The Buyer shall comply with Sch. 3 and shall pay the Price within 30 days.',
      'The Buyer shall comply with Sch. 2 and shall pay the Price within 60 days.',
    ],
    [
      'per cent.',
      'Interest accrues at 2.5 per cent. a year on (a) the Price; and (b) the Fee.',
      'Interest accrues at 4.5 per cent. a year on (a) the Price; and (b) the Fee.',
      'Interest accrues at 2.5 per cent. a year on (a) the Price; and (b) the Deposit.',
    ],
    // the twenty-first review: an abbreviation before a closing mark, and names' abbreviations
    [
      'etc.)',
      'Comply with the Act (Treatment of Claimants etc.) Act 2004 within 60 days of the Start.',
      'Comply with the Act (Treatment of Claimants etc.) Act 2004 within 30 days of the Start.',
      'Comply with the Act (Treatment of Claimants etc.) Act 2004 within 60 days of the Date.',
    ],
    [
      'Bros.',
      'The Supplier may assign this Agreement to Smith Bros. Limited at any time.',
      'The Supplier may not assign this Agreement to Smith Bros. Limited at any time.',
      'The Supplier may assign this Agreement to Smith Bros. Limited at no time.',
    ],
    [
      'Messrs.',
      'Notices go to Messrs. Jones and Smith at the address in clause 2.',
      'Notices go to Messrs. Jones and Smith at the address in clause 3.',
      'Notices go to Messrs. Jones and Brown at the address in clause 2.',
    ],
  ])('after %s: asked', (_what, base, main, draft) => {
    expect(combineWords(base, main, draft)).toBeUndefined();
  });

  it('a bracket starts a sentence only with a capital directly inside: "(a)" does not', () => {
    expect(
      combineWords(
        'Is the Fee due? (a) the Buyer pays it; and (b) the Seller invoices it.',
        'Is the Fee payable? (a) the Buyer pays it; and (b) the Seller invoices it.',
        'Is the Fee due? (a) the Buyer pays it; and (b) the Agent invoices it.',
      ),
    ).toBeUndefined();
    expect(
      combineWords(
        'The Fee is due monthly. (The Agent may waive it.)',
        'The Fee is due weekly. (The Agent may waive it.)',
        'The Fee is due monthly. (The Agent may not waive it.)',
      )?.text,
    ).toBe('The Fee is due weekly. (The Agent may not waive it.)');
  });

  it('a stop before a capital ends a sentence, unless after a dotted run (in doubt, asked)', () => {
    expect(
      combineWords(
        'Rent is due at 9 a.m. Payment is made to the landlord.',
        'Rent is due at 10 a.m. Payment is made to the landlord.',
        'Rent is due at 9 a.m. Payment is made to the owner.',
      ),
    ).toBeUndefined();
    expect(
      combineWords(
        'Rent is due monthly. Payment is made to the landlord.',
        'Rent is due weekly. Payment is made to the landlord.',
        'Rent is due monthly. Payment is made to the owner.',
      )?.text,
    ).toBe('Rent is due weekly. Payment is made to the owner.');
  });
});

describe('a paragraph both sides reworded, in different sentences', () => {
  const base = [
    plain('1. Definitions apply throughout this Agreement.'),
    paragraph(
      `${run('The tenant shall pay ')}${run('the rent', true)}${run(' monthly. Payment is due in advance to the landlord.')}`,
    ),
    plain('3. Notices must be in writing.'),
  ];
  const main = [
    base[0],
    paragraph(
      `${run('The tenant must pay ')}${run('the rent', true)}${run(' monthly. Payment is due in advance to the landlord.')}`,
    ),
    base[2],
  ];
  const draft = [
    base[0],
    paragraph(
      `${run('The tenant shall pay ')}${run('the rent', true)}${run(' monthly. Payment is due in arrears to the landlord.')}`,
    ),
    base[2],
  ];

  it('holds both edits, keeps Main’s bold words, says so, and passes the check', async () => {
    const out = await merge(base, main, draft);
    expect(out.result.conflicts).toEqual([]);
    expect(out.texts[1]).toBe(
      'The tenant must pay the rent monthly. Payment is due in arrears to the landlord.',
    );
    expect(out.back.blocks[1].runs?.filter((r) => r.b).map((r) => r.text)).toEqual(['the rent']);
    expect(out.check.residue).toEqual([]);
    // every combined paragraph, by its merged block and whole text (the fifteenth web look)
    expect(combinedOf(out.result)).toEqual([
      {
        block: 1,
        text: 'The tenant must pay the rent monthly. Payment is due in arrears to the landlord.',
      },
    ]);
    expect(out.notices.join(' ')).toContain(
      'One paragraph holds both Main’s edit and the draft’s, which changed different sentences: “The tenant must pay the rent monthly. Payment is due in a…”. Read it through before merging.',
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
        `${run('The tenant shall pay ')}${run('the rent', true)}${run(' monthly. Payment is due in arrears to the landlord.', true)}`,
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
    expect(out.texts[1]).toBe(
      'The tenant must pay the rent monthly. Payment is due in advance to the owner.',
    );
    expect(out.check.residue).toEqual([]);
  });
});

const clause = (text: string) => [
  plain('1. Definitions apply throughout this Agreement.'),
  plain(text),
  plain('3. Notices must be in writing.'),
];

describe('a paragraph both sides reworded in one sentence (the nineteenth review, should 5)', () => {
  it.each([
    [
      'a negation and a change of scope',
      'The Licensee may sublicense the Software to any person.',
      'The Licensee may not sublicense the Software to any person.',
      'The Licensee may sublicense the Software to any Affiliate.',
    ],
    [
      'an amount and its period',
      'The Fee is GBP 1,000 per month, payable in advance.',
      'The Fee is GBP 1,000 per year, payable in advance.',
      'The Fee is GBP 12,000 per month, payable in advance.',
    ],
    [
      'a cap and its exception',
      'Liability is capped at GBP 1m except for fraud.',
      'Liability is capped at GBP 5m except for fraud.',
      'Liability is capped at GBP 1m except for fraud or wilful default.',
    ],
  ])('%s: asked, Main’s kept until decided, no notice of a combination', async (_what, b, m, d) => {
    const out = await merge(clause(b), clause(m), clause(d));
    expect(out.result.conflicts.map((c) => c.kind)).toEqual(['paragraph']);
    expect(out.texts[1]).toBe(m);
    expect(out.notices.join(' ')).not.toContain('One paragraph holds both');
  });
});

describe('every combined paragraph listed (the fifteenth web look)', () => {
  it('lists all of them with their merged blocks, past the five the notice quotes', async () => {
    const two = (first: string, second: string) =>
      plain(`${first} pays rent. It is due ${second}.`);
    const base = Array.from({ length: 7 }, () => two('The tenant', 'monthly'));
    const main = [plain('A heading Main added.'), ...base.map(() => two('The lessee', 'monthly'))];
    const draft = base.map(() => two('The tenant', 'weekly'));
    const out = await merge(base, main, draft);
    expect(out.result.conflicts).toEqual([]);
    const text = 'The lessee pays rent. It is due weekly.';
    expect(combinedOf(out.result)).toEqual(
      Array.from({ length: 7 }, (_, i) => ({ block: i + 1, text })),
    );
    for (const { block } of combinedOf(out.result) ?? []) expect(out.texts[block]).toBe(text);
    expect(out.notices.join(' ')).toContain('and 2 more');
  });
  it('is absent when nothing was combined', async () => {
    const base = [plain('One sentence here.')];
    const out = await merge(base, [plain('One sentence there.')], base);
    expect(combinedOf(out.result)).toBeUndefined();
  });
});
