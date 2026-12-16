/**
 * What a workbook holds besides its cells (C3): defined names, notes, data
 * validation, conditional formats and hidden sheets. Each is merged three
 * ways, kept by both writers, and held to the three-way rule by the
 * self-check, which finds one that did not arrive.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { MergeConflict } from '../../src/engine/types';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import type { WorkbookModel } from '../../src/engine/xlsx/types';
import { must } from '../helpers';
import {
  fill,
  greaterThan,
  itemWorkbook as plainWorkbook,
  validations,
  wholeBetween,
  type ItemBook,
} from './builders/items';
import { FORMS, inForm, type Form } from './builders/strict';

const BASE: ItemBook = {
  sheets: [
    {
      name: 'S',
      rows: [
        [1, 2, 3],
        [4, 5, 6],
      ],
      tail: greaterThan('A1:A2', 3, 0) + validations(wholeBetween('B1:B2', 0, 10)),
      notes: { C1: 'Base note' },
    },
    { name: 'T', rows: [[7]] },
  ],
  names: [{ name: 'Rate', formula: 'S!$A$1' }],
  dxfs: [fill('FF0000')],
};

/** Main types a cell; the draft changes one item of every kind. */
function versions(form: Form, extraSheet?: 'plain' | 'with a note') {
  const itemWorkbook = (book: ItemBook): Buffer => inForm(form, plainWorkbook(book));
  const main = structuredClone(BASE);
  must(main.sheets[0].rows, 'rows')[1][0] = 40;
  const draft = structuredClone(BASE);
  must(draft.names, 'names').push({ name: 'Tax', formula: 'S!$B$1' });
  draft.sheets[0].tail =
    greaterThan('A1:A2', 3, 0) +
    greaterThan('B1:B2', 1, 1, 2) +
    validations(wholeBetween('B1:B2', 0, 99));
  draft.dxfs = [fill('FF0000'), fill('00FF00')];
  draft.sheets[0].notes = { C1: 'Base note', A2: 'Draft note' };
  draft.sheets[1].state = 'hidden';
  // a sheet added on the draft: the patch writer brings it in, but not with a note of its own, which
  // sends the merge to the rebuild writer
  if (extraSheet === 'plain') draft.sheets.push({ name: 'U', rows: [[9]] });
  if (extraSheet === 'with a note')
    draft.sheets.push({ name: 'U', rows: [[9]], notes: { A1: 'Added note' } });
  return { base: itemWorkbook(BASE), main: itemWorkbook(main), branch: itemWorkbook(draft) };
}

async function models(files: { base: Buffer; main: Buffer; branch: Buffer }) {
  return Promise.all([parseXlsx(files.base), parseXlsx(files.main), parseXlsx(files.branch)]);
}

/** A workbook's items, as a person reads them. */
function items(model: WorkbookModel) {
  return {
    names: (model.names ?? []).map((name) => `${name.name}=${name.formula}`),
    sheets: model.sheets.map((sheet) => ({
      name: sheet.name,
      state: sheet.state,
      notes: sheet.notes,
      validations: sheet.validations?.map((rule) => `${rule.ref} ${rule.text}`),
      formats: sheet.conditionalFormats?.map((rule) => `${rule.ref} ${rule.text}`),
    })),
  };
}

const decideAll = (conflicts: MergeConflict[], choice: string): Record<string, string> =>
  Object.fromEntries(conflicts.map((conflict) => [conflict.id, choice]));

// every test in both forms of Open XML (the fifteenth review, must 2)
describe.each(FORMS)('in %s form', (form) => {
  const itemWorkbook = (book: ItemBook): Buffer => inForm(form, plainWorkbook(book));
  describe.each([
    ['patch', undefined],
    ['patch', 'plain'],
    ['rebuild', 'with a note'],
  ] as const)('the %s writer (a sheet added: %s)', (writer, extraSheet) => {
    it('writes every item the draft changed, beside Main’s cell, and checks clean', async () => {
      const files = versions(form, extraSheet);
      const merged = xlsxEngine.merge(...(await models(files)), {});
      expect(merged.conflicts).toEqual([]);
      const out = await merged.write(files);
      expect(out.writer).toBe(writer);
      const written = await parseXlsx(out.buffer);
      expect(items(written)).toEqual(items(merged.model));
      expect(items(written).names).toEqual(['Rate=S!$A$1', 'Tax=S!$B$1']);
      expect(items(written).sheets[0]).toMatchObject({
        notes: { '1:3': 'Base note', '2:1': 'Draft note' },
        validations: ['B1:B2 Whole number between 0 and 99'],
        formats: [
          'A1:A2 Cell value greater than 3: fill #FF0000',
          'B1:B2 Cell value greater than 1: fill #00FF00',
        ],
      });
      expect(written.sheets[1].state).toBe('hidden');
      expect(written.sheets[0].cells['2:1']?.value).toBe(40);
      expect(merged.selfCheck(written).residue).toEqual([]);
    });
  });

  describe('the self-check of items', () => {
    it('names an item that did not arrive', async () => {
      const files = versions(form);
      const merged = xlsxEngine.merge(...(await models(files)), {});
      // Main's file as if it were the merged one: Main's cell is there, the draft's items are not
      const residue = merged.selfCheck(await parseXlsx(files.main)).residue;
      expect(residue).toEqual(
        expect.arrayContaining([
          'The draft’s change to the defined name Tax did not arrive in the merged file.',
          'The draft’s change to the note on S!A2 did not arrive in the merged file.',
          'The draft’s change to whether “T” is shown did not arrive in the merged file.',
        ]),
      );
    });
  });

  describe('an item both sides changed', () => {
    it('is a conflict, and the chosen side’s value is written and checks clean', async () => {
      const main = structuredClone(BASE);
      main.names = [{ name: 'Rate', formula: 'S!$A$2' }];
      const draft = structuredClone(BASE);
      draft.names = [{ name: 'Rate', formula: 'S!$B$2' }];
      const files = {
        base: itemWorkbook(BASE),
        main: itemWorkbook(main),
        branch: itemWorkbook(draft),
      };
      const versionsRead = await models(files);
      const first = xlsxEngine.merge(...versionsRead, {});
      expect(first.conflicts.map((conflict) => conflict.kind)).toEqual(['item']);
      for (const [choice, formula] of [
        ['main', 'S!$A$2'],
        ['branch', 'S!$B$2'],
      ]) {
        const merged = xlsxEngine.merge(...versionsRead, decideAll(first.conflicts, choice));
        const written = await parseXlsx((await merged.write(files)).buffer);
        expect(written.names).toEqual([{ name: 'Rate', formula }]);
        expect(merged.selfCheck(written).residue).toEqual([]);
      }
    });
  });

  describe('notes on a sheet without any', () => {
    it('add a comments part, its drawing, their relationships and content types', async () => {
      const draft = structuredClone(BASE);
      draft.sheets[1].notes = { A1: 'First note on T' };
      const files = {
        base: itemWorkbook(BASE),
        main: itemWorkbook(BASE),
        branch: itemWorkbook(draft),
      };
      const merged = xlsxEngine.merge(...(await models(files)), {});
      const out = await merged.write(files);
      const written = await parseXlsx(out.buffer);
      expect(written.sheets[1].notes).toEqual({ '1:1': 'First note on T' });
      expect(merged.selfCheck(written).residue).toEqual([]);
      const zip = await JSZip.loadAsync(out.buffer);
      const types = await must(zip.file('[Content_Types].xml'), 'types').async('string');
      const sheet = await must(zip.file('xl/worksheets/sheet2.xml'), 'sheet').async('string');
      const rels = await must(zip.file('xl/worksheets/_rels/sheet2.xml.rels'), 'rels').async(
        'string',
      );
      expect(sheet).toMatch(/<legacyDrawing [^>]*r:id="rIdCs\d+"\/><\/worksheet>$/);
      expect(rels).toMatch(/relationships\/comments" Target="..\/comments\d\.xml"/);
      expect(types).toMatch(/PartName="\/xl\/comments\d\.xml" ContentType="[^"]*comments\+xml"/);
      const vml = await must(
        zip.file(/vmlDrawing\d\.vml$/).find((file) => !file.name.endsWith('1.vml')),
        'the new drawing',
      ).async('string');
      expect(vml).toMatch(/<x:Row>0<\/x:Row><x:Column>0<\/x:Column>/);
    });

    it('are removed with their boxes when the draft deletes them', async () => {
      const draft = structuredClone(BASE);
      delete draft.sheets[0].notes;
      const files = {
        base: itemWorkbook(BASE),
        main: itemWorkbook(BASE),
        branch: itemWorkbook(draft),
      };
      const merged = xlsxEngine.merge(...(await models(files)), {});
      const out = await merged.write(files);
      const written = await parseXlsx(out.buffer);
      expect(written.sheets[0].notes).toBeUndefined();
      expect(merged.selfCheck(written).residue).toEqual([]);
      const vml = await must(
        (await JSZip.loadAsync(out.buffer)).file('xl/drawings/vmlDrawing1.vml'),
        'vml',
      ).async('string');
      expect(vml).not.toContain('ObjectType="Note"');
    });
  });

  describe('hiding the sheet shown first', () => {
    it('shows the first visible sheet instead', async () => {
      const draft = structuredClone(BASE);
      draft.sheets[0].state = 'hidden';
      const files = {
        base: itemWorkbook(BASE),
        main: itemWorkbook(BASE),
        branch: itemWorkbook(draft),
      };
      const merged = xlsxEngine.merge(...(await models(files)), {});
      const out = await merged.write(files);
      const workbook = await must(
        (await JSZip.loadAsync(out.buffer)).file('xl/workbook.xml'),
        'wb',
      ).async('string');
      expect(workbook).toMatch(/<sheet name="S"[^>]* state="hidden"/);
      expect(workbook).toMatch(/<workbookView activeTab="1"\/>/);
    });
  });
});
