/**
 * Every character of visible text in a document's body is in the model, or
 * the model says what it does not hold (third review, item 2): text in a table
 * nested in a cell, or in a content control or custom XML inside a cell, is
 * compared and merged like any other.
 */
import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { diffDocs } from '../../src/engine/docx/diff';
import { docxEngine } from '../../src/engine/docx/engine';
import { parseDocx } from '../../src/engine/docx/parse';
import { documentParts } from './builders/packages';
import { buildZip } from './builders/zip';
import { isKind } from '../../src/engine/common/file-kinds';

const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const table = (...cells: string[]) =>
  `<w:tbl><w:tr>${cells.map((cell) => `<w:tc>${cell}</w:tc>`).join('')}</w:tr></w:tbl>`;
const docOf = (body: string) => buildZip(documentParts(body));

/** Ways of putting a price inside a table cell. */
const WRAPPED: Array<[string, (price: string) => string]> = [
  ['a table nested in the cell', (price) => table(p('Item') + table(p('Price'), p(price)) + p(''))],
  [
    'a content control in the cell',
    (price) => table(p('Rent'), `<w:sdt><w:sdtContent>${p(price)}</w:sdtContent></w:sdt>`),
  ],
  [
    'custom XML in the cell',
    (price) => table(p('Rent'), `<w:customXml w:element="price">${p(price)}</w:customXml>`),
  ],
  // the tenth review's guard (package-complete.test.ts): a row or a cell wrapped whole
  [
    'a content control around the cell',
    (price) =>
      `<w:tbl><w:tr><w:tc>${p('Rent')}</w:tc><w:sdt><w:sdtContent><w:tc>${p(price)}</w:tc></w:sdtContent></w:sdt></w:tr></w:tbl>`,
  ],
  [
    'a content control around the row',
    (price) =>
      `<w:tbl><w:sdt><w:sdtContent><w:tr><w:tc>${p('Rent')}</w:tc><w:tc>${p(price)}</w:tc></w:tr></w:sdtContent></w:sdt></w:tbl>`,
  ],
  [
    'custom XML around the row',
    (price) =>
      `<w:tbl><w:customXml w:element="line"><w:tr><w:tc>${p('Rent')}</w:tc><w:tc>${p(price)}</w:tc></w:tr></w:customXml></w:tbl>`,
  ],
];

describe.each(WRAPPED)('text in %s', (_where, wrap) => {
  const files = {
    base: docOf(p('Intro') + wrap('EUR 100') + p('End')),
    main: docOf(p('Intro, reworded by Main') + wrap('EUR 100') + p('End')),
    branch: docOf(p('Intro') + wrap('EUR 900') + p('End')),
  };

  it('is compared', async () => {
    const [base, branch] = await Promise.all([parseDocx(files.base), parseDocx(files.branch)]);
    expect(branch.blocks[1].text).toContain('EUR 900');
    expect(diffDocs(base, branch).counts).toMatchObject({ modified: 1 });
    expect(branch.notices).toBeUndefined();
  });

  it('is merged: the draft’s change arrives beside Main’s', async () => {
    const [base, main, branch] = await Promise.all([
      parseDocx(files.base),
      parseDocx(files.main),
      parseDocx(files.branch),
    ]);
    const merged = docxEngine.merge(base, main, branch, {});
    expect(merged.conflicts).toEqual([]);
    const after = await parseDocx((await merged.write(files)).buffer);
    const text = after.blocks.map((block) => block.text).join('\n');
    expect(text).toContain('EUR 900');
    expect(text).toContain('reworded by Main');
    expect(merged.selfCheck(after).residue).toEqual([]);
  });
});

describe('text the model does not hold', () => {
  it('in a text box is named in a notice, which every diff and merge carries: compared with its paragraph, not word by word', async () => {
    const box = `<w:p><w:r><w:t>Before</w:t></w:r><w:r><w:pict><w:txbxContent>${p('Boxed words')}</w:txbxContent></w:pict></w:r></w:p>`;
    const model = await parseDocx(docOf(box));
    expect(model.notices).toEqual([
      expect.stringMatching(
        /^Text in text boxes is not compared word by word \(such as “Boxed words”\)\. A change to it is named as the text in text boxes of the paragraph that holds the box/,
      ),
    ]);
    expect(diffDocs(model, model).notices).toEqual(model.notices);
    expect(docxEngine.merge(model, model, model, {}).notices).toEqual(model.notices);
  });

  it('is none when tracked deletions are the only text left out: the tracked changes have their own', async () => {
    const tracked = `<w:p><w:r><w:t>Kept</w:t></w:r><w:del w:id="1" w:author="A"><w:r><w:delText>gone</w:delText></w:r></w:del></w:p>`;
    const model = await parseDocx(docOf(tracked));
    expect(model.tracked).toEqual({ insertions: 0, deletions: 1, authors: ['A'] });
    expect(model.notices).toEqual([
      'This document has tracked changes (1 deletion, by A). They are compared and merged as if accepted; paragraphs written unchanged keep them as tracked changes.',
    ]);
  });
});

describe('every real document', () => {
  const dir = join(__dirname, '../fixtures/real/docx');
  /** Real files with text the model does not hold, and where it is. */
  const KNOWN: Record<string, RegExp> = {
    'WordWithAttachments.docx': /^Text in text boxes is not compared word by word/,
    'delins.docx': /^This document has tracked changes \(32 insertions and 4 deletions, by pavel\)/,
  };

  it.each(readdirSync(dir).filter((name) => isKind(name, 'docx')))(
    '%s: the model holds all its body text, or says what it does not',
    async (name) => {
      const model = await parseDocx(readFileSync(join(dir, name)));
      if (KNOWN[name]) expect(model.notices).toEqual([expect.stringMatching(KNOWN[name])]);
      else expect(model.notices).toBeUndefined();
    },
  );
});
