/**
 * Copies the app stamped on download come back in merges (the twelfth review,
 * must 4): the stamp (Countersign's custom properties) is the app's, not a
 * change of either side, so a merge of stamped versions, in any mix, carries
 * both sides' changes and names nothing lost.
 */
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
