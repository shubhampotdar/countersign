/**
 * Every conflict kind, decided by every option it offers, gives a merged
 * file that passes its self-check: a decision is the person's choice, never
 * residue (the web ninth look). Until then both choices of a conflict over a
 * table column the other side deleted, "Keep it as merged (#REF!)" and
 * "Remove the defined name", failed the check ("… did not arrive in the
 * merged file"), so the merge was held whatever the person picked.
 *
 * The cases are generated over the kinds: each scenario raises one or more
 * conflicts, and each conflict is decided by each of its options in turn
 * (the others left at their defaults), then all of them by the same option
 * where they offer it.
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { docxEngine } from '../../src/engine/docx/engine';
import type { MergeConflict, Resolutions } from '../../src/engine/types';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { makeXlsx } from '../helpers';
import { docWithItems } from './builders/doc-items';
import { workbookParts, worksheet } from './builders/packages';
import { tableBook, withColumnDeleted } from './builders/table-book';
import { buildZip } from './builders/zip';

interface Scenario {
  name: string;
  format: 'xlsx' | 'docx';
  files: () => Promise<[Buffer, Buffer, Buffer]>;
}

const ROWS = [
  ['Item', 'Amount', 'Note'],
  ['Rent', 1000, 'monthly'],
  ['Service', 120, 'quarterly'],
  ['Insurance', 300, 'yearly'],
];
const rows = (edit: (rows: (string | number)[][]) => void = () => {}) => {
  const copy = ROWS.map((row) => [...row]);
  edit(copy);
  return copy;
};

const TABLE_NAMES =
  '<definedNames><definedName name="Ex">Table1[Extra]</definedName><definedName name="ExSum">SUM(Table1[[#Data],[Extra]])</definedName></definedNames>';

async function withWorkbookXml(book: Buffer, edit: (xml: string) => string): Promise<Buffer> {
  const zip = await JSZip.loadAsync(book);
  zip.file('xl/workbook.xml', edit((await zip.file('xl/workbook.xml')?.async('string')) ?? ''));
  return zip.generateAsync({ type: 'nodebuffer' });
}

async function withSheetXml(book: Buffer, edit: (xml: string) => string): Promise<Buffer> {
  const zip = await JSZip.loadAsync(book);
  const path = 'xl/worksheets/sheet1.xml';
  zip.file(path, edit((await zip.file(path)?.async('string')) ?? ''));
  return zip.generateAsync({ type: 'nodebuffer' });
}

const namedBook = (target: string): Buffer =>
  buildZip(
    workbookParts(
      [
        worksheet(
          '<sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row><row r="3"><c r="A3"><v>3</v></c></row></sheetData>',
        ),
      ],
      `<definedNames><definedName name="Total">${target}</definedName></definedNames>`,
    ),
  );

const VALIDATION =
  '</sheetData><dataValidations count="1"><dataValidation type="list" allowBlank="1" sqref="G2"><formula1>INDEX(Table1[Extra],1)</formula1></dataValidation></dataValidations>';

const FIXTURE = join(__dirname, 'fixtures/row-replace-edit');
const fixture = (name: string) => readFileSync(join(FIXTURE, `${name}.xlsx`));

/** A sheet of quarters in `order`, with 999 typed in Q3 of row 3 when asked. */
const quarters = (order: number[], typed?: number) =>
  makeXlsx({
    S: [
      ['Item', ...order.map((q) => `Q${q}`)],
      ...[2, 3, 4].map((r) => [
        `i${r}`,
        ...order.map((q) => (typed !== undefined && r === 3 && q === 3 ? typed : r * q * 7)),
      ]),
    ],
  });

const doc = (paragraphs: string[]) => docWithItems({ paragraphs });

/** Inputs in A, a rate typed in B. */
const rated = (inputs: number[], rates: number[]) =>
  makeXlsx({ S: [['Input', 'Rate'], ...inputs.map((v, i) => [v, rates[i]])] });

/** Names, a region each, and amounts. */
const people = (names: string[], amounts: number[]) =>
  makeXlsx({
    S: [
      ['Name', 'Region', 'Amount'],
      ...names.map((name, i) => [name, ['North', 'South', 'East', 'West'][i], amounts[i]]),
    ],
  });

const SCENARIOS: Scenario[] = [
  {
    name: 'a cell both sides changed',
    format: 'xlsx',
    files: async () =>
      Promise.all([
        makeXlsx({ S: rows() }),
        makeXlsx({ S: rows((r) => (r[1][1] = 1100)) }),
        makeXlsx({ S: rows((r) => (r[1][1] = 1200)) }),
      ]),
  },
  {
    name: 'a formula both sides changed',
    format: 'xlsx',
    files: async () =>
      Promise.all([
        makeXlsx({ S: rows((r) => r[1].push('=B2*2')) }),
        makeXlsx({ S: rows((r) => r[1].push('=B2*3')) }),
        makeXlsx({ S: rows((r) => r[1].push('=B2*4')) }),
      ]),
  },
  {
    name: 'a row Main deleted and the draft edited',
    format: 'xlsx',
    files: async () =>
      Promise.all([
        makeXlsx({ S: rows() }),
        makeXlsx({ S: rows((r) => r.splice(2, 1)) }),
        makeXlsx({ S: rows((r) => (r[2][1] = 150)) }),
      ]),
  },
  {
    name: 'a column the draft deleted and Main edited',
    format: 'xlsx',
    files: async () =>
      Promise.all([
        makeXlsx({ S: rows() }),
        makeXlsx({ S: rows((r) => (r[2][2] = 'monthly now')) }),
        makeXlsx({ S: rows((r) => r.forEach((row) => row.splice(2, 1))) }),
      ]),
  },
  {
    name: 'a sheet Main deleted and the draft edited',
    format: 'xlsx',
    files: async () =>
      Promise.all([
        makeXlsx({ S: rows(), T: [['Other'], [1]] }),
        makeXlsx({ S: rows() }),
        makeXlsx({ S: rows(), T: [['Other'], [2]] }),
      ]),
  },
  {
    name: 'a sheet both sides renamed differently',
    format: 'xlsx',
    files: async () =>
      Promise.all([
        makeXlsx({ S: rows(), T: [['Other'], [1]] }),
        makeXlsx({ S: rows(), Costs: [['Other'], [1]] }),
        makeXlsx({ S: rows(), Spend: [['Other'], [1]] }),
      ]),
  },
  {
    name: 'a sheet both sides added under one name',
    format: 'xlsx',
    files: async () =>
      Promise.all([
        makeXlsx({ S: rows() }),
        makeXlsx({ S: rows(), New: [['Main'], [1]] }),
        makeXlsx({ S: rows(), New: [['Draft'], [2]] }),
      ]),
  },
  {
    name: 'a row Main edited and the draft replaced',
    format: 'xlsx',
    files: async () => [fixture('base'), fixture('edited'), fixture('replaced')],
  },
  {
    name: 'a row Main replaced and the draft edited',
    format: 'xlsx',
    files: async () => [fixture('base'), fixture('replaced'), fixture('edited')],
  },
  {
    name: 'a column Main moved and the draft edited',
    format: 'xlsx',
    files: async () =>
      Promise.all([quarters([1, 2, 3]), quarters([3, 1, 2]), quarters([1, 2, 3], 999)]),
  },
  {
    name: 'a defined name both sides changed',
    format: 'xlsx',
    files: async () => [namedBook('S1!$A$1'), namedBook('S1!$A$2'), namedBook('S1!$A$3')],
  },
  {
    name: 'names the draft added over a table column Main deleted',
    format: 'xlsx',
    files: async () => {
      const base = tableBook({ note: 'base', extraColumn: 'Extra' });
      return [
        base,
        await withColumnDeleted(base, 'C'),
        await withWorkbookXml(base, (xml) => xml.replace('</sheets>', `</sheets>${TABLE_NAMES}`)),
      ];
    },
  },
  {
    name: 'names Main added over a table column the draft deleted',
    format: 'xlsx',
    files: async () => {
      const base = tableBook({ note: 'base', extraColumn: 'Extra' });
      return [
        base,
        await withWorkbookXml(base, (xml) => xml.replace('</sheets>', `</sheets>${TABLE_NAMES}`)),
        await withColumnDeleted(base, 'C'),
      ];
    },
  },
  {
    name: 'a validation Main added over a table column the draft deleted',
    format: 'xlsx',
    files: async () => {
      const base = tableBook({ note: 'base', extraColumn: 'Extra' });
      return [
        base,
        await withSheetXml(base, (xml) => xml.replace('</sheetData>', VALIDATION)),
        await withColumnDeleted(base, 'C'),
      ];
    },
  },
  {
    name: 'a paragraph both sides changed',
    format: 'docx',
    files: async () => [
      doc(['First', 'Middle', 'Last']),
      doc(['First', 'Middle by Main', 'Last']),
      doc(['First', 'Middle by the draft', 'Last']),
    ],
  },
  {
    name: 'a paragraph Main deleted and the draft edited',
    format: 'docx',
    files: async () => [
      doc(['First', 'Middle', 'Last']),
      doc(['First', 'Last']),
      doc(['First', 'Middle by the draft', 'Last']),
    ],
  },
  {
    // read two ways: Main pasted the inputs up a row (values typed over, or a row deleted and one added)
    name: 'inputs Main pasted one row up, a rate the draft retyped in one of those rows',
    format: 'xlsx',
    files: async () => {
      const flat = [0.1, 0.1, 0.1, 0.1, 0.1];
      return Promise.all([
        rated([4, 7, 2, 9, 5], flat),
        rated([7, 2, 9, 5, 1], flat),
        rated([4, 7, 2, 9, 5], [0.1, 0.1, 0.2, 0.1, 0.1]),
      ]);
    },
  },
  {
    // read two ways: names corrected in place, or the two records moved past each other
    name: 'two names the draft swapped, an amount Main edited in one of those rows',
    format: 'xlsx',
    // Alice and Bob with the same amount: following Bob, the draft changed only his region, so nothing further is asked
    files: async () => {
      const names = ['Alice', 'Bob', 'Carol', 'Dave'];
      const amounts = [100, 100, 300, 400];
      return Promise.all([
        people(names, amounts),
        people(names, [100, 250, 300, 400]),
        people(['Bob', 'Alice', 'Carol', 'Dave'], amounts),
      ]);
    },
  },
];

async function decided(scenario: Scenario, files: Buffer[], resolutions: Resolutions) {
  const engine = scenario.format === 'xlsx' ? xlsxEngine : docxEngine;
  const [base, main, branch] = files;
  const models = await Promise.all(files.map((file) => engine.parse(file)));
  // each engine takes its own models: these are the one engine's
  const merge = engine.merge as (...args: unknown[]) => ReturnType<typeof xlsxEngine.merge>;
  const result = merge(models[0], models[1], models[2], resolutions);
  const written = await result.write({ base, main, branch });
  return result.selfCheck((await engine.parse(written.buffer)) as never);
}

const raised = new Map<string, MergeConflict[]>();
async function conflictsOf(scenario: Scenario, files: Buffer[]): Promise<MergeConflict[]> {
  const known = raised.get(scenario.name);
  if (known) return known;
  const engine = scenario.format === 'xlsx' ? xlsxEngine : docxEngine;
  const models = await Promise.all(files.map((file) => engine.parse(file)));
  const merge = engine.merge as (...args: unknown[]) => ReturnType<typeof xlsxEngine.merge>;
  const { conflicts } = merge(models[0], models[1], models[2], {});
  raised.set(scenario.name, conflicts);
  return conflicts;
}

describe('every conflict kind, decided by every option, passes the self-check', () => {
  it.each(SCENARIOS.map((scenario) => [scenario.name, scenario] as const))(
    '%s',
    async (_, scenario) => {
      const files = await scenario.files();
      const conflicts = await conflictsOf(scenario, files);
      expect(conflicts.length, 'the scenario raises a conflict').toBeGreaterThan(0);
      const failed: string[] = [];
      const record = (what: string, check: Awaited<ReturnType<typeof decided>>) => {
        if (!check.ok)
          failed.push(`${what}: ${JSON.stringify(check.residue ?? check).slice(0, 400)}`);
      };
      for (const conflict of conflicts)
        for (const option of conflict.options)
          record(
            `${conflict.kind} ${conflict.location} → ${option.key}`,
            await decided(scenario, files, { [conflict.id]: option.key }),
          );
      const keys = new Set(conflicts.flatMap((conflict) => conflict.options.map((o) => o.key)));
      for (const key of keys) {
        const all = Object.fromEntries(
          conflicts
            .filter((conflict) => conflict.options.some((option) => option.key === key))
            .map((conflict) => [conflict.id, key]),
        );
        record(`all → ${key}`, await decided(scenario, files, all));
      }
      expect(failed).toEqual([]);
    },
  );

  it('the scenarios cover every kind a workbook or a document raises here', async () => {
    const kinds = new Set<string>();
    for (const scenario of SCENARIOS)
      for (const conflict of await conflictsOf(scenario, await scenario.files()))
        kinds.add(conflict.kind);
    expect([...kinds].toSorted()).toEqual(
      [
        'cell',
        'col-delete-edit',
        'item',
        'paragraph',
        'paragraph-delete-edit',
        'row-delete-edit',
        'row-reading',
        'row-replace-edit',
        'sheet-add-add',
        'sheet-delete-edit',
        'sheet-rename',
      ].toSorted(),
    );
  });
});
