/**
 * A text box in a Word table cell goes with its cell (the twelfth review,
 * should 6): a table's cells hold their boxes' text, so one side editing a
 * box and the other another cell of the table is two cells changed, merged
 * cell by cell, and never the box lost as "formatting".
 */
import { describe, expect, it } from 'vitest';
import { docxEngine } from '../../src/engine/docx/engine';
import { buildZip } from './builders/zip';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const p = (text: string) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const withBox = (text: string, box: string) =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r><w:r><w:pict><v:shape style="width:100pt;height:40pt"><v:textbox><w:txbxContent>${p(box)}</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>`;
const tc = (inner: string) =>
  `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;

function doc(a: string, box: string): Buffer {
  const table = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${tc(p(a))}${tc(p('b'))}</w:tr><w:tr>${tc(p('c'))}${tc(withBox('d', box))}</w:tr></w:tbl>`;
  return buildZip([
    {
      name: '[Content_Types].xml',
      content: `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
    },
    {
      name: '_rels/.rels',
      content: `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
    },
    {
      name: 'word/document.xml',
      content: `${XML}<w:document xmlns:w="${W}" xmlns:v="urn:schemas-microsoft-com:vml"><w:body>${p('Intro')}${table}${p('End')}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`,
    },
  ]);
}

async function merged(base: Buffer, main: Buffer, draft: Buffer) {
  const models = await Promise.all([base, main, draft].map((file) => docxEngine.parse(file)));
  const result = docxEngine.merge(models[0], models[1], models[2], {});
  const written = await result.write({ base, main, branch: draft });
  const again = await docxEngine.parse(written.buffer);
  return {
    conflicts: result.conflicts,
    lost: written.lost ?? [],
    rows: again.blocks.find((block) => block.kind === 'table')?.rows ?? [],
    ok: result.selfCheck(again).ok,
  };
}

describe('a text box in a table cell', () => {
  it('the draft edits the box, Main another cell: both arrive', async () => {
    const out = await merged(doc('a', 'Box one'), doc('a main', 'Box one'), doc('a', 'Box TWO'));
    expect(out.conflicts).toEqual([]);
    expect(out.lost).toEqual([]);
    expect(out.rows[0][0]).toBe('a main');
    expect(out.rows[1][1]).toContain('Box TWO');
    expect(out.ok).toBe(true);
  });

  it('Main edits the box, the draft another cell: both arrive', async () => {
    const out = await merged(doc('a', 'Box one'), doc('a', 'Box TWO'), doc('a draft', 'Box one'));
    expect(out.conflicts).toEqual([]);
    expect(out.lost).toEqual([]);
    expect(out.rows[0][0]).toBe('a draft');
    expect(out.rows[1][1]).toContain('Box TWO');
    expect(out.ok).toBe(true);
  });
});
