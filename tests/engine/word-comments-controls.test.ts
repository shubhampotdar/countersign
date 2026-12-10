/**
 * Word comments and content controls through a merge (asked for beside the
 * sixth review's guards). The body's merge carries each paragraph with the
 * comment marks and content controls in it; the comments themselves are
 * merged comment by comment (docx/comments-merge.ts). Each case: the
 * draft's change is in the merged document, or named in `lost`; the merged
 * document checks clean and is not one Word repairs.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { validatePackage } from '../../src/engine/common/validate';
import { docxEngine } from '../../src/engine/docx/engine';
import { parseDocx } from '../../src/engine/docx/parse';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml';

const p = (text: string): string => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const comment = (id: number, text: string): string =>
  `<w:comment w:id="${id}" w:author="A" w:date="2026-01-01T00:00:00Z"><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:comment>`;
const commented = (id: number, text: string): string =>
  `<w:p><w:commentRangeStart w:id="${id}"/><w:r><w:t xml:space="preserve">${text}</w:t></w:r><w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r></w:p>`;
const control = (alias: string, text: string): string =>
  `<w:sdt><w:sdtPr><w:alias w:val="${alias}"/><w:tag w:val="${alias}"/></w:sdtPr><w:sdtContent>${p(text)}</w:sdtContent></w:sdt>`;
const inlineControl = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">Client: </w:t></w:r><w:sdt><w:sdtPr><w:alias w:val="Client"/></w:sdtPr><w:sdtContent><w:r><w:t>${text}</w:t></w:r></w:sdtContent></w:sdt></w:p>`;

/** A document of `body`, with these comments when given. */
async function doc(body: string, comments?: string): Promise<Buffer> {
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${TYPE}.document.main+xml"/>${comments ? `<Override PartName="/word/comments.xml" ContentType="${TYPE}.comments+xml"/>` : ''}</Types>`,
  );
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
  );
  if (comments) {
    zip.file(
      'word/_rels/document.xml.rels',
      `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="${PR}"><Relationship Id="rC" Type="${R}/comments" Target="comments.xml"/></Relationships>`,
    );
    zip.file(
      'word/comments.xml',
      `<?xml version="1.0" encoding="UTF-8"?><w:comments xmlns:w="${W}">${comments}</w:comments>`,
    );
  }
  return zip.generateAsync({ type: 'nodebuffer' });
}

const problemKey = (problem: { where: string; message: string }): string =>
  `${problem.where} ${problem.message}`;

/** The merge of the three, written: its body, its comments, what it lost. */
async function merged(base: Buffer, main: Buffer, draft: Buffer) {
  const result = docxEngine.merge(
    await parseDocx(base),
    await parseDocx(main),
    await parseDocx(draft),
    {},
  );
  expect(result.unresolved).toEqual([]);
  const written = await result.write({ base, main, branch: draft });
  expect(result.selfCheck(await parseDocx(written.buffer)).residue).toEqual([]);
  const before = new Set(
    [base, main, draft].flatMap((file) => validatePackage(file).map(problemKey)),
  );
  expect(
    validatePackage(written.buffer).filter((problem) => !before.has(problemKey(problem))),
  ).toEqual([]);
  const zip = await JSZip.loadAsync(written.buffer);
  return {
    body: (await zip.file('word/document.xml')?.async('string')) ?? '',
    comments: (await zip.file('word/comments.xml')?.async('string')) ?? '',
    lost: written.lost ?? [],
  };
}

describe('comments through a merge', () => {
  it('the draft’s first comment, while Main rewords another paragraph: both arrive', async () => {
    const out = await merged(
      await doc(p('one') + p('two')),
      await doc(p('ONE') + p('two')),
      await doc(p('one') + commented(0, 'two'), comment(0, 'check this')),
    );
    expect(out.lost).toEqual([]);
    expect(out.body).toContain('ONE');
    expect(out.body).toContain('<w:commentReference w:id="0"/>');
    expect(out.comments).toContain('check this');
  });

  it('a comment the draft added beside Main’s comments: both are in the merged document', async () => {
    const out = await merged(
      await doc(commented(0, 'one') + p('two'), comment(0, 'first')),
      await doc(commented(0, 'ONE') + p('two'), comment(0, 'first')),
      await doc(
        commented(0, 'one') + commented(1, 'two'),
        comment(0, 'first') + comment(1, 'second'),
      ),
    );
    expect(out.lost).toEqual([]);
    expect(out.comments).toContain('first');
    expect(out.comments).toContain('second');
  });

  it('a comment the draft reworded, while Main rewords another paragraph: the draft’s words', async () => {
    const out = await merged(
      await doc(p('one') + commented(0, 'two'), comment(0, 'check')),
      await doc(p('ONE') + commented(0, 'two'), comment(0, 'check')),
      await doc(p('one') + commented(0, 'two'), comment(0, 'check twice')),
    );
    expect(out.lost).toEqual([]);
    expect(out.comments).toContain('check twice');
  });

  it('a comment each reworded, and one each added: all four in the merged document', async () => {
    const out = await merged(
      await doc(
        commented(0, 'one') + commented(1, 'two') + p('three') + p('four'),
        comment(0, 'first') + comment(1, 'second'),
      ),
      await doc(
        commented(0, 'one') + commented(1, 'two') + commented(2, 'three') + p('four'),
        comment(0, 'first by main') + comment(1, 'second') + comment(2, 'main adds'),
      ),
      await doc(
        commented(0, 'one') + commented(1, 'two') + p('three') + commented(3, 'four'),
        comment(0, 'first') + comment(1, 'second by draft') + comment(3, 'draft adds'),
      ),
    );
    expect(out.lost).toEqual([]);
    for (const words of ['first by main', 'second by draft', 'main adds', 'draft adds'])
      expect(out.comments).toContain(words);
  });

  it('a comment both reworded: Main’s, and the draft’s named', async () => {
    const out = await merged(
      await doc(p('one') + commented(0, 'two'), comment(0, 'check')),
      await doc(p('one') + commented(0, 'two'), comment(0, 'main says')),
      await doc(p('one') + commented(0, 'two'), comment(0, 'draft says')),
    );
    expect(out.comments).toContain('main says');
    expect(out.lost).toEqual([
      'The draft’s change to the comment 0, which Main also changed: Main’s is kept.',
    ]);
  });

  it('a comment the draft deleted with its marks: gone from the merged document', async () => {
    const out = await merged(
      await doc(p('one') + commented(0, 'two'), comment(0, 'check')),
      await doc(p('ONE') + commented(0, 'two'), comment(0, 'check')),
      // Word drops the part with the last comment
      await doc(p('one') + p('two')),
    );
    expect(out.body).not.toContain('commentReference');
    expect(out.comments).not.toContain('check');
  });
});

describe('content controls through a merge', () => {
  it.each([
    ['a block control’s text', control('Client', 'Acme'), control('Client', 'Beta'), 'Beta'],
    ['an inline control’s text', inlineControl('Acme'), inlineControl('Beta'), 'Beta'],
    ['a control retagged', control('Client', 'Acme'), control('Customer', 'Acme'), 'Customer'],
  ])('%s, changed by the draft while Main rewords another paragraph', async (_, was, now, seen) => {
    const out = await merged(
      await doc(p('one') + was),
      await doc(p('ONE') + was),
      await doc(p('one') + now),
    );
    expect(out.lost).toEqual([]);
    expect(out.body).toContain('ONE');
    expect(out.body).toContain('<w:sdtContent>');
    expect(out.body).toContain(seen);
  });
});
