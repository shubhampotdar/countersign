/**
 * Body content the document reader cannot read is named, never passed over
 * (fourth review, check d): a document embedded whole (altChunk), and an
 * element of a kind the reader does not know.
 */
import { describe, expect, it } from 'vitest';
import { parseDocx } from '../../src/engine/docx/parse';
import { documentParts } from './builders/packages';
import { buildZip } from './builders/zip';

const p = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;

describe('content the reader cannot read', () => {
  it.each([
    [
      'an embedded document',
      '<w:altChunk r:id="rId9" xmlns:r="urn:r"/>',
      '1 embedded document (altChunk)',
    ],
    ['an unknown element', '<w:futureThing/>', '1 element “w:futureThing”'],
  ])('%s gives a notice', async (_, element, named) => {
    const model = await parseDocx(buildZip(documentParts(p('a') + element + p('b'))));
    expect(model.notices).toEqual([
      `Some content is not compared or merged: ${named}. Changes to it are not shown, and a merge keeps the version it comes from as it is.`,
    ]);
  });

  it('markers and ranges give none', async () => {
    const model = await parseDocx(
      buildZip(
        documentParts(
          `<w:bookmarkStart w:id="0" w:name="x"/>${p('a')}<w:bookmarkEnd w:id="0"/><w:proofErr/>`,
        ),
      ),
    );
    expect(model.notices).toBeUndefined();
  });
});
