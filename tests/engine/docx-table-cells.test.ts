/**
 * A Word table both sides reworded in different cells is merged cell by cell
 * (review 7, S6). Before, any change on both sides made the table one
 * conflict. It stays one unit when the grid or the formatting differs, or
 * when both sides reworded the same cell.
 */
import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { docxEngine } from '../../src/engine/docx/engine';
import { parseDocx } from '../../src/engine/docx/parse';

const base = readFileSync('tests/fixtures/real/docx/TestTableCellAlign.docx');

async function reworded(...swaps: Array<[string, string]>): Promise<Buffer> {
  const zip = await JSZip.loadAsync(base);
  let xml = await (zip.file('word/document.xml')?.async('string') ?? '');
  for (const [from, to] of swaps) {
    expect(xml).toContain(`>${from}</w:t>`);
    xml = xml.replace(`>${from}</w:t>`, `>${to}</w:t>`);
  }
  zip.file('word/document.xml', xml);
  return zip.generateAsync({ type: 'nodebuffer' });
}

async function words(): Promise<string[]> {
  const xml =
    (await (await JSZip.loadAsync(base)).file('word/document.xml')?.async('string')) ?? '';
  return [...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)]
    .map((match) => match[1])
    .filter((text) => /[A-Za-z]{3,}/.test(text));
}

async function merged(main: Buffer, draft: Buffer) {
  const [b, m, d] = await Promise.all([base, main, draft].map((file) => parseDocx(file)));
  return docxEngine.merge(b, m, d, {});
}

describe('a table both sides reworded', () => {
  it('in different cells: both rewordings, no conflict, and the check holds', async () => {
    const list = await words();
    const [first, last] = [list[0], list[list.length - 1]];
    const main = await reworded([first, `${first} (Main)`]);
    const draft = await reworded([last, `${last} (draft)`]);
    const result = await merged(main, draft);
    expect(result.conflicts).toEqual([]);
    const out = await result.write({ base, main, branch: draft });
    const text = (await parseDocx(out.buffer)).blocks.map((block) => block.text).join('\n');
    expect(text).toContain(`${first} (Main)`);
    expect(text).toContain(`${last} (draft)`);
    expect(result.selfCheck(await parseDocx(out.buffer)).ok).toBe(true);
  });

  it('in the same cell, differently: one conflict', async () => {
    const [first] = await words();
    const result = await merged(
      await reworded([first, `${first} (Main)`]),
      await reworded([first, `${first} (draft)`]),
    );
    expect(result.conflicts).toHaveLength(1);
  });
});
