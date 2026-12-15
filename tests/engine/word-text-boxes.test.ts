/**
 * The text of a text box goes with the paragraph that holds it (eleventh
 * review, should 4): a side that changed it changed that paragraph, so the
 * merge takes the paragraph from that side, and both sides changing it is
 * a conflict. The notice says what is true of it.
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { docxEngine } from '../../src/engine/docx/engine';

const base = readFileSync(join(__dirname, '../fixtures/real/docx/WordWithAttachments.docx'));

async function documentXml(bytes: Buffer): Promise<string> {
  return (await (await JSZip.loadAsync(bytes)).file('word/document.xml')?.async('string')) ?? '';
}

async function variant(change: (xml: string) => string): Promise<Buffer> {
  const zip = await JSZip.loadAsync(base);
  const xml = await documentXml(base);
  const changed = change(xml);
  expect(changed).not.toBe(xml);
  zip.file('word/document.xml', changed);
  return zip.generateAsync({ type: 'nodebuffer' });
}

// “dictionary” is in a text box; “English” in a paragraph of its own
const inBox = (xml: string) => xml.replace('dictionary', 'glossary');
const outside = (xml: string) => xml.replace('<w:t>English', '<w:t>Anglais');

async function merged(main: Buffer, draft: Buffer) {
  const [b, m, d] = await Promise.all([base, main, draft].map(async (f) => docxEngine.parse(f)));
  const result = docxEngine.merge(b, m, d, {});
  return { result, b, d };
}

describe('a text box', () => {
  it('the draft edited, while Main edited another paragraph: both reach the merged file', async () => {
    const { result } = await merged(await variant(outside), await variant(inBox));
    expect(result.conflicts).toEqual([]);
    const written = await result.write({
      base,
      main: await variant(outside),
      branch: await variant(inBox),
    });
    const xml = await documentXml(written.buffer);
    expect(xml).toContain('glossary');
    expect(xml).not.toContain('dictionary');
    expect(xml).toContain('Anglais');
  });

  it('Main edited, the draft edited another paragraph: Main’s box stays', async () => {
    const main = await variant(inBox);
    const draft = await variant(outside);
    const { result } = await merged(main, draft);
    expect(result.conflicts).toEqual([]);
    const xml = await documentXml((await result.write({ base, main, branch: draft })).buffer);
    expect(xml).toContain('glossary');
    expect(xml).toContain('Anglais');
  });

  it('both sides changed differently: a conflict, never a silent winner', async () => {
    const main = await variant((xml) => xml.replace('dictionary', 'lexicon'));
    const draft = await variant(inBox);
    const { result } = await merged(main, draft);
    expect(result.conflicts.length).toBeGreaterThan(0);
  });

  it('is a change the comparison shows, and the notice says how', async () => {
    const draft = await variant(inBox);
    const [b, d] = await Promise.all([docxEngine.parse(base), docxEngine.parse(draft)]);
    const diff = docxEngine.diff(b, d);
    expect(diff.alsoDifferent).toEqual([
      expect.stringMatching(/^the text in text boxes in paragraph \d+$/),
    ]);
    const notices = [...(b.notices ?? []), ...(d.notices ?? [])];
    expect(notices.some((notice) => /text boxes/.test(notice))).toBe(true);
    for (const notice of notices.filter((one) => /text boxes/.test(one))) {
      expect(notice).not.toMatch(/not shown|keeps Main’s/);
      expect(notice).toMatch(
        /is named as the text in text boxes of the paragraph that holds the box/,
      );
    }
  });
});
