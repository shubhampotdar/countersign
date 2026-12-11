/**
 * Word styles and numbering in comparisons (the tenth review, not reached):
 * a document that differs from another only in a style's definition, a list's
 * numbering, or which style or list level a paragraph takes is never "No
 * changes". The definitions are in parts the model does not read (styles.xml,
 * numbering.xml), so must 4's residue names them ("the styles", "the numbering
 * of lists"); a paragraph's style or list level is its own markup, so the
 * paragraph is listed as changed.
 *
 * Generated: over every real document with styles or numbering, one value of
 * one kind changed at a chosen occurrence.
 */
import { readFileSync } from 'node:fs';
import * as fc from 'fast-check';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { docxEngine } from '../../src/engine/docx/engine';
import type { DocModel } from '../../src/engine/docx/parse';

const DOCS = 'tests/fixtures/real/docx';

interface Mutation {
  part: string;
  /** the element whose value changes, its value captured */
  element: RegExp;
  /** a different value for it */
  next: (value: string) => string;
  /** what the comparison says: a residue line, or a paragraph listed */
  said: RegExp | 'paragraph';
}

const MUTATIONS: Record<string, Mutation> = {
  'a list level’s number format': {
    part: 'word/numbering.xml',
    element: /<w:numFmt w:val="([^"]+)"\/>/g,
    next: (value) => (value === 'upperRoman' ? 'decimal' : 'upperRoman'),
    said: /^the numbering of lists$/,
  },
  'a list level’s first number': {
    part: 'word/numbering.xml',
    element: /<w:start w:val="(\d+)"\/>/g,
    next: (value) => String(Number(value) + 3),
    said: /^the numbering of lists$/,
  },
  'a list level’s text': {
    part: 'word/numbering.xml',
    element: /<w:lvlText w:val="([^"]*)"\/>/g,
    next: (value) => `${value})`,
    said: /^the numbering of lists$/,
  },
  'a style’s font size': {
    part: 'word/styles.xml',
    element: /<w:sz w:val="(\d+)"\/>/g,
    next: (value) => String(Number(value) + 6),
    said: /^the styles$/,
  },
  'a style’s name': {
    part: 'word/styles.xml',
    element: /<w:name w:val="([^"]+)"\/>/g,
    next: (value) => `${value} renamed`,
    said: /^the styles$/,
  },
  'a paragraph’s style': {
    part: 'word/document.xml',
    element: /<w:pStyle w:val="([^"]+)"\/>/g,
    next: (value) => (value === 'Title' ? 'Subtitle' : 'Title'),
    said: 'paragraph',
  },
  'a paragraph’s list level': {
    part: 'word/document.xml',
    element: /<w:ilvl w:val="(\d+)"\/>/g,
    next: (value) => String((Number(value) + 1) % 9),
    said: 'paragraph',
  },
  'a paragraph’s list': {
    part: 'word/document.xml',
    element: /<w:numId w:val="(\d+)"\/>/g,
    next: (value) => String(Number(value) + 1),
    said: 'paragraph',
  },
};

const FILES = [
  'ComplexNumberedLists.docx',
  'delins.docx',
  'heading123.docx',
  'IllustrativeCases.docx',
  'TestDocument.docx',
  'rtl.docx',
  'testComment.docx',
  'PageSpecificHeadFoot.docx',
  'FieldCodes.docx',
];

const parts = new Map<string, Map<string, string>>();
const originals = new Map<string, DocModel>();

/** Each file's text parts, read once. */
async function partsOf(file: string): Promise<Map<string, string>> {
  const known = parts.get(file);
  if (known) return known;
  const zip = await JSZip.loadAsync(readFileSync(`${DOCS}/${file}`));
  const out = new Map<string, string>();
  for (const name of ['word/document.xml', 'word/styles.xml', 'word/numbering.xml']) {
    const text = await zip.file(name)?.async('string');
    if (text !== undefined) out.set(name, text);
  }
  parts.set(file, out);
  originals.set(file, await docxEngine.parse(readFileSync(`${DOCS}/${file}`)));
  return out;
}

/** Every (file, mutation) pair the file has an occurrence for, with how many it has. */
async function cases(): Promise<Array<[string, string, number]>> {
  const out: Array<[string, string, number]> = [];
  for (const file of FILES)
    for (const [name, mutation] of Object.entries(MUTATIONS)) {
      const text = (await partsOf(file)).get(mutation.part);
      const count = text ? [...text.matchAll(mutation.element)].length : 0;
      if (count) out.push([file, name, count]);
    }
  return out;
}

/** The file with the `at`-th occurrence of the mutation's element given its next value. */
async function mutated(file: string, mutation: Mutation, at: number): Promise<Buffer> {
  const text = (await partsOf(file)).get(mutation.part) ?? '';
  let seen = -1;
  const changed = text.replace(mutation.element, (whole, value: string) => {
    seen++;
    return seen === at ? whole.replace(`"${value}"`, `"${mutation.next(value)}"`) : whole;
  });
  const zip = await JSZip.loadAsync(readFileSync(`${DOCS}/${file}`));
  zip.file(mutation.part, changed);
  return zip.generateAsync({ type: 'nodebuffer' });
}

describe('Word styles and numbering in comparisons', () => {
  it('every kind of change is found in some real document', async () => {
    const found = new Set((await cases()).map(([, name]) => name));
    expect([...found].toSorted()).toEqual(Object.keys(MUTATIONS).toSorted());
  });

  it('generated: one value changed is never "No changes", and is said where it is', async () => {
    const all = await cases();
    await fc.assert(
      fc.asyncProperty(
        fc
          .constantFrom(...all)
          .chain(([file, name, count]) =>
            fc.tuple(fc.constant(file), fc.constant(name), fc.integer({ min: 0, max: count - 1 })),
          ),
        async ([file, name, at]) => {
          const mutation = MUTATIONS[name];
          const before = originals.get(file) as DocModel;
          const after = await docxEngine.parse(await mutated(file, mutation, at));
          const diff = docxEngine.diff(before, after);
          const what = `${name} (occurrence ${at}) in ${file}`;
          expect(diff.counts.changes, what).toBeGreaterThan(0);
          if (mutation.said === 'paragraph')
            expect(
              diff.blocks.some((block) => block.status !== 'same'),
              what,
            ).toBe(true);
          else
            expect(diff.alsoDifferent ?? [], what).toContainEqual(
              expect.stringMatching(mutation.said),
            );
        },
      ),
      { numRuns: 60 },
    );
  });
});
