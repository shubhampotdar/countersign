/**
 * The document merge self-check must tie every explanation to the paragraph it
 * explains: a change or a decision about one paragraph may not excuse a
 * difference in another. Written files are stood in for by models, so each
 * test can describe exactly what a faulty writer produced.
 */
import { describe, expect, it } from 'vitest';
import { mergeDocs } from '../../src/engine/docx/merge';
import type { DocModel } from '../../src/engine/docx/parse';
import { selfCheckDocx } from '../../src/engine/docx/selfcheck';

const doc = (...texts: string[]): DocModel => ({
  blocks: texts.map((text, index) => ({ index, kind: 'p', text })),
});

const TERM = 'The term is five years from the commencement date.';
const RENT = 'Rent is payable monthly in advance on the first day of each month.';
const USE = 'The premises may be used only as a dental practice.';
const USE_EDITED = 'The premises may be used only as a dental or medical practice.';
const SIGNAGE = 'Tenant may install one sign at the entrance of the suite.';

describe('document merge self-check', () => {
  it('does not let a decision about one paragraph excuse a duplicated paragraph elsewhere', () => {
    const base = doc(TERM, RENT, USE);
    const main = doc(TERM, RENT);
    const draft = doc(TERM, RENT, USE_EDITED);
    const merge = mergeDocs(base, main, draft, { 'paradel|2': 'keep' });
    expect(merge.conflicts.map((conflict) => conflict.resolution)).toEqual(['keep']);
    expect(selfCheckDocx(base, main, draft, merge.model, merge.conflicts).residue).toEqual([]);

    // a writer that also copied the rent paragraph a second time
    const written = doc(TERM, RENT, USE_EDITED, RENT);
    const check = selfCheckDocx(base, main, draft, written, merge.conflicts);
    expect(check.ok).toBe(false);
    expect(check.residue.some((line) => line.includes('Rent is payable monthly'))).toBe(true);
  });

  it('does not let one insertion excuse two copies of it', () => {
    const base = doc(TERM, RENT);
    const main = doc(TERM, SIGNAGE, RENT);
    const draft = doc(TERM, SIGNAGE, RENT);
    const merge = mergeDocs(base, main, draft);
    expect(selfCheckDocx(base, main, draft, merge.model, merge.conflicts).ok).toBe(true);

    const written = doc(TERM, SIGNAGE, SIGNAGE, RENT);
    const check = selfCheckDocx(base, main, draft, written, merge.conflicts);
    expect(check.ok).toBe(false);
    expect(check.residue[0]).toContain('Tenant may install one sign');
  });

  it('does not let one side keep a paragraph the other side changed', () => {
    const base = doc(TERM, RENT, USE);
    const main = doc(TERM, RENT, USE_EDITED);
    const draft = doc(TERM, SIGNAGE, RENT, USE);
    const merge = mergeDocs(base, main, draft);
    expect(selfCheckDocx(base, main, draft, merge.model, merge.conflicts).ok).toBe(true);

    // Main's edit lost: the use clause written as the starting point had it
    const written = doc(TERM, SIGNAGE, RENT, USE);
    const check = selfCheckDocx(base, main, draft, written, merge.conflicts);
    expect(check.ok).toBe(false);
  });
});
