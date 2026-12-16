/**
 * Bookmarks both sides add (the sixteenth review, should 2). Word reads one
 * place per bookmark name, whatever its case, and one bookmark per id. Both
 * sides adding "Clause" (each with id 1) wrote two, silently: the draft's
 * REF Clause would resolve to Main's paragraph. A name both sides hold in
 * different paragraphs is asked, one side's bookmark staying; each bookmark
 * written gets an id of its own.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { docxEngine } from '../../src/engine/docx/engine';
import type { Resolutions } from '../../src/engine/types';
import { documentParts } from './builders/packages';
import { buildZip } from './builders/zip';

const doc = (body: string) => buildZip(documentParts(body));
const p = (text: string) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const marked = (text: string, name: string, id: number) =>
  `<w:p><w:bookmarkStart w:id="${id}" w:name="${name}"/><w:r><w:t xml:space="preserve">${text}</w:t></w:r><w:bookmarkEnd w:id="${id}"/></w:p>`;
const P = ['One', 'Two', 'Three', 'Four', 'Five'].map(p);

/** The written document's bookmarks: each start's name and id, each end's id, in order. */
async function merged(
  main: string[],
  draft: string[],
  resolutions: Resolutions = {},
  base: string[] = P,
) {
  const files = [doc(base.join('')), doc(main.join('')), doc(draft.join(''))];
  const [b, m, d] = await Promise.all(files.map((file) => docxEngine.parse(file)));
  const result = docxEngine.merge(b, m, d, resolutions);
  const written = await result.write({ base: files[0], main: files[1], branch: files[2] });
  const xml =
    (await (await JSZip.loadAsync(written.buffer)).file('word/document.xml')?.async('string')) ??
    '';
  const starts = [...xml.matchAll(/<w:bookmarkStart w:id="(\d+)" w:name="([^"]+)"/g)].map(
    (match) => `${match[2]}#${match[1]}`,
  );
  const ends = [...xml.matchAll(/<w:bookmarkEnd w:id="(\d+)"/g)].map((match) => match[1]);
  const check = result.selfCheck(await docxEngine.parse(written.buffer));
  return { conflicts: result.conflicts, starts, ends, check };
}

describe('bookmarks both sides add (the sixteenth review, should 2)', () => {
  const main = [marked('One', 'Clause', 1), ...P.slice(1)];
  const draft = [...P.slice(0, 3), marked('Four', 'Clause', 1), P[4]];

  it('one name, two paragraphs: asked; each option keeps one bookmark of that name', async () => {
    const asked = await merged(main, draft);
    expect(asked.conflicts.map((conflict) => conflict.id)).toEqual(['item|bookmark|clause']);
    const kept = await merged(main, draft, { 'item|bookmark|clause': 'main' });
    expect(kept.starts).toEqual(['Clause#1']);
    expect(kept.ends).toEqual(['1']);
    expect(kept.check.ok).toBe(true);
    const theirs = await merged(main, draft, { 'item|bookmark|clause': 'branch' });
    expect(theirs.starts).toEqual(['Clause#1']);
    expect(theirs.check.ok).toBe(true);
  });

  it('names that differ only in case are one name to Word: asked', async () => {
    const asked = await merged(
      [marked('One', 'clause', 1), ...P.slice(1)],
      [...P.slice(0, 3), marked('Four', 'CLAUSE', 1), P[4]],
    );
    expect(asked.conflicts.map((conflict) => conflict.id)).toEqual(['item|bookmark|clause']);
  });

  it('different names under one id: no question, and each gets an id of its own', async () => {
    const out = await merged(
      [marked('One', 'A1', 7), ...P.slice(1)],
      [...P.slice(0, 3), marked('Four', 'B1', 7), P[4]],
    );
    expect(out.conflicts).toEqual([]);
    expect(out.starts).toEqual(['A1#7', 'B1#8']);
    expect(out.ends).toEqual(['7', '8']);
    expect(out.check.ok).toBe(true);
  });

  it('a bookmark one side added, kept where it was on the other: no question', async () => {
    const out = await merged(main, [...P.slice(0, 4), p('Five, reworded')]);
    expect(out.conflicts).toEqual([]);
    expect(out.starts).toEqual(['Clause#1']);
  });

  it('a paragraph holding a bookmark the draft doubled, Main leaving it as it was: no question', async () => {
    // the full sweep's `p (doubled)` on TestDocument.docx and rtl.docx: Main changed nothing of the
    // bookmark, so the draft's placing stands, as it wrote it
    const base = [marked('One', 'Clause', 1), ...P.slice(1)];
    const out = await merged(base, [base[0], ...base], {}, base);
    expect(out.conflicts).toEqual([]);
    expect(out.starts).toEqual(['Clause#1', 'Clause#2']);
    expect(out.check.ok).toBe(true);
  });
});
