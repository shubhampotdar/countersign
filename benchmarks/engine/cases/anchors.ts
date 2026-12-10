/**
 * Following a page of comments to the latest version: the server asks
 * `mapAnchor` once per comment thread written on an older version, each time
 * about the same two versions. Each case is 200 comments on files at the
 * limits, so it measures that the alignment is made once for the pair.
 */
import { DEFAULT_LIMITS as L } from '../../../src/engine/common/limits';
import { docxEngine } from '../../../src/engine/docx/engine';
import type { DocModel } from '../../../src/engine/docx/parse';
import { xlsxEngine } from '../../../src/engine/xlsx/engine';
import type { WorkbookModel } from '../../../src/engine/xlsx/types';
import { operationCase, type OperationCases } from './types';
import { document, fourSheets, paragraph, plain, sheetName } from './writes';

const COMMENTS = 200;

interface Versions {
  from: Buffer;
  to: Buffer;
}

export const CASES: OperationCases = {
  'mapAnchor-workbook': operationCase({
    operation: `mapAnchor × ${COMMENTS} comments`,
    what: `the cell limit over four sheets, a row inserted at the top of each in the later version; ${COMMENTS} cell comments spread over them`,
    prepare: async (): Promise<Versions> => ({
      from: fourSheets(),
      to: fourSheets(plain, () => 1),
    }),
    load: async (files: Versions): Promise<[WorkbookModel, WorkbookModel]> => [
      await xlsxEngine.parse(files.from),
      await xlsxEngine.parse(files.to),
    ],
    run: ([from, to]: [WorkbookModel, WorkbookModel]) => {
      const rows = Math.floor((L.cells - 100) / 40);
      const mapped = Array.from({ length: COMMENTS }, (_, i) => {
        const r = 1 + Math.floor((i * rows) / COMMENTS);
        return xlsxEngine.mapAnchor(from, to, { sheet: sheetName(i % 4), r, c: 1 + (i % 10) });
      });
      if (mapped.some((anchor) => anchor === null)) throw new Error('a comment was not followed');
      return mapped;
    },
  }),
  'mapAnchor-document': operationCase({
    operation: `mapAnchor × ${COMMENTS} comments`,
    what: `${(L.paragraphs - 10).toLocaleString('en-US')} paragraphs, every hundredth reworded in the later version; ${COMMENTS} paragraph comments spread over them`,
    prepare: async (): Promise<Versions> => ({
      from: document(paragraph),
      to: document((i) => (i % 100 === 0 ? `Neu: ${paragraph(i)}` : paragraph(i))),
    }),
    load: async (files: Versions): Promise<[DocModel, DocModel]> => [
      await docxEngine.parse(files.from),
      await docxEngine.parse(files.to),
    ],
    run: ([from, to]: [DocModel, DocModel]) => {
      const count = from.blocks.length;
      const mapped = Array.from({ length: COMMENTS }, (_, i) =>
        docxEngine.mapAnchor(from, to, { block: Math.floor((i * count) / COMMENTS) }),
      );
      if (mapped.some((anchor) => anchor === null)) throw new Error('a comment was not followed');
      return mapped;
    },
  }),
};
