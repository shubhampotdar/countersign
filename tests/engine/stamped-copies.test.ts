/**
 * Copies the app stamped on download come back in merges (the twelfth review,
 * must 4): the stamp (Countersign's custom properties) is the app's, not a
 * change of either side, so a merge of stamped versions, in any mix, carries
 * both sides' changes and names nothing lost.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { docxEngine } from '../../src/engine/docx/engine';
import { stampPackage } from '../../src/engine/stamp';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { docWithItems } from './builders/doc-items';
import { workbookParts, worksheet } from './builders/packages';
import { buildZip } from './builders/zip';

const stamped = (file: Buffer, version: number, label: string): Promise<Buffer> =>
  stampPackage(
    file,
    {
      versionId: version,
      fileId: 9,
      fileName: 'x',
      label,
      sha256: 'ab'.repeat(32),
      downloadedAt: '2026-12-15T00:00:00Z',
    },
    { secret: 'k' },
  );

const book = (b1: number, b2: number): Buffer =>
  buildZip(
    workbookParts([
      worksheet(
        `<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Item</t></is></c><c r="B1"><v>${b1}</v></c></row><row r="2"><c r="B2"><v>${b2}</v></c></row></sheetData>`,
      ),
    ]),
  );

/** Each of the three versions stamped or not: all eight mixes. */
const MIXES = [0, 1, 2, 3, 4, 5, 6, 7].map((bits) => [bits & 1, bits & 2, bits & 4].map(Boolean));
const LABELS = ['base', 'main', 'draft'];
const named = (mix: boolean[]) =>
  mix.some(Boolean) ? mix.flatMap((on, i) => (on ? [LABELS[i]] : [])).join(', ') : 'none';

async function versions(files: Buffer[], mix: boolean[]): Promise<Buffer[]> {
  return Promise.all(
    files.map((file, i) => (mix[i] ? stamped(file, i + 1, `version ${i + 1}`) : file)),
  );
}

describe('a workbook merged from stamped copies', () => {
  it.each(MIXES.map((mix) => [named(mix), mix] as const))('stamped: %s', async (_what, mix) => {
    const [base, main, draft] = await versions([book(1, 2), book(10, 2), book(1, 20)], mix);
    const models = await Promise.all([base, main, draft].map((file) => xlsxEngine.parse(file)));
    const result = xlsxEngine.merge(models[0], models[1], models[2], {});
    expect(result.conflicts).toEqual([]);
    const written = await result.write({ base, main, branch: draft });
    expect(written.lost ?? []).toEqual([]);
    const again = await xlsxEngine.parse(written.buffer);
    expect([again.sheets[0].cells['1:2']?.value, again.sheets[0].cells['2:2']?.value]).toEqual([
      10, 20,
    ]);
    const check = result.selfCheck(again);
    expect(check.residue).toEqual([]);
    expect(check.ok).toBe(true);
  });
});

/** A document of three paragraphs. */
const doc = (first: string, last: string) => docWithItems({ paragraphs: [first, 'Middle', last] });

describe('a document merged from stamped copies', () => {
  it.each(MIXES.map((mix) => [named(mix), mix] as const))('stamped: %s', async (_what, mix) => {
    const [base, main, draft] = await versions(
      [doc('First', 'Last'), doc('First Main', 'Last'), doc('First', 'Last draft')],
      mix,
    );
    const models = await Promise.all([base, main, draft].map((file) => docxEngine.parse(file)));
    const result = docxEngine.merge(models[0], models[1], models[2], {});
    expect(result.conflicts).toEqual([]);
    const written = await result.write({ base, main, branch: draft });
    expect(written.lost ?? []).toEqual([]);
    const again = await docxEngine.parse(written.buffer);
    expect(again.blocks.map((block) => block.text)).toEqual(['First Main', 'Middle', 'Last draft']);
    expect(result.selfCheck(again).ok).toBe(true);
  });
});

const PROPERTIES = (inner: string) =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">${inner}</Properties>`;

/** The file with a custom property Owner of `owner` (its part, relationship and type added if it had none). */
async function owned(file: Buffer, owner: string): Promise<Buffer> {
  const zip = await JSZip.loadAsync(file);
  const now = (await zip.file('docProps/custom.xml')?.async('string')) ?? PROPERTIES('');
  const property = `<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Owner"><vt:lpwstr>${owner}</vt:lpwstr></property>`;
  const existing = /<property [^>]*name="Owner"[^>]*>[\s\S]*?<\/property>/;
  zip.file(
    'docProps/custom.xml',
    existing.test(now)
      ? now.replace(existing, property)
      : now.replace('</Properties>', `${property}</Properties>`),
  );
  const types = (await zip.file('[Content_Types].xml')?.async('string')) ?? '';
  if (!types.includes('/docProps/custom.xml'))
    zip.file(
      '[Content_Types].xml',
      types.replace(
        '</Types>',
        '<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/></Types>',
      ),
    );
  const rels = (await zip.file('_rels/.rels')?.async('string')) ?? '';
  if (!rels.includes('docProps/custom.xml'))
    zip.file(
      '_rels/.rels',
      rels.replace(
        '</Relationships>',
        '<Relationship Id="rIdCustom" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml"/></Relationships>',
      ),
    );
  return zip.generateAsync({ type: 'nodebuffer' });
}

describe('a stamped draft that changed another custom property (the thirteenth review, F)', () => {
  it.each([
    ['workbook', xlsxEngine, book(1, 2), book(10, 2), book(1, 20)],
    [
      'document',
      docxEngine,
      doc('First', 'Last'),
      doc('First Main', 'Last'),
      doc('First', 'Last draft'),
    ],
  ] as const)('%s: the property carried, the draft’s stamp not', async (_, engine, b, m, d) => {
    const base = await owned(b, 'Ann');
    const main = await owned(m, 'Ann');
    const draft = await owned(await stamped(await owned(d, 'Ann'), 1, 'Main version 1'), 'Bob');
    const models = await Promise.all(
      [base, main, draft].map((file) => engine.parse(file as Buffer)),
    );
    // the engines take their own models: each pair here is one engine's
    const result = (engine.merge as (...args: unknown[]) => ReturnType<typeof xlsxEngine.merge>)(
      models[0],
      models[1],
      models[2],
      {},
    );
    expect(result.conflicts).toEqual([]);
    const written = await result.write({ base, main, branch: draft });
    expect(written.lost ?? []).toEqual([]);
    const custom =
      (await (
        await JSZip.loadAsync(written.buffer)
      )
        .file('docProps/custom.xml')
        ?.async('string')) ?? '';
    expect(custom).toContain('<vt:lpwstr>Bob</vt:lpwstr>');
    expect(custom).not.toMatch(/name="Countersign/);
  });
});
