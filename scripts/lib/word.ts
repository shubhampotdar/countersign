/**
 * Builds the seed Word documents from a list of paragraphs, so each seeded version of a document
 * is an exact, readable edit of the previous one: words changed, paragraphs inserted, deleted or
 * moved.
 */
import { AlignmentType, Document, HeadingLevel, Packer, Paragraph, TextRun } from 'docx';

/** A paragraph and its role: the title, the subtitle under it ('sub'), a heading ('h') or body text ('p'). */
export type Para = ['title' | 'sub' | 'h' | 'p', string];

// Paragraph spacing, in twentieths of a point (12 pt, 6 pt and 8 pt).
const SPACE_12PT = 240;
const SPACE_6PT = 120;
const SPACE_8PT = 160;
/** Body text size, in half-points (11 pt). */
const BODY_HALF_POINTS = 22;

function toParagraph([kind, text]: Para): Paragraph {
  switch (kind) {
    case 'title':
      return new Paragraph({ text, heading: HeadingLevel.TITLE, alignment: AlignmentType.CENTER });
    case 'sub':
      return new Paragraph({
        children: [new TextRun({ text, italics: true })],
        alignment: AlignmentType.CENTER,
        spacing: { after: SPACE_12PT },
      });
    case 'h':
      return new Paragraph({
        text,
        heading: HeadingLevel.HEADING_1,
        spacing: { before: SPACE_12PT, after: SPACE_6PT },
      });
    case 'p':
      return new Paragraph({
        children: [new TextRun(text)],
        spacing: { after: SPACE_8PT },
        alignment: AlignmentType.JUSTIFIED,
      });
  }
}

export async function buildWordDocument(
  paragraphs: Para[],
  properties: { creator: string; title: string },
): Promise<Buffer> {
  const doc = new Document({
    creator: properties.creator,
    title: properties.title,
    styles: { default: { document: { run: { font: 'Calibri', size: BODY_HALF_POINTS } } } },
    sections: [{ children: paragraphs.map(toParagraph) }],
  });
  return Buffer.from(await Packer.toBuffer(doc));
}
