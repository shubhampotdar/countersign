/**
 * A formula as a person writes it and as a file stores it (the tenth review,
 * must 1): =IFS, XLOOKUP, TEXTJOIN, MAXIFS, STDEV.S, IFNA, SWITCH, DAYS and
 * CEILING.MATH were typed and written without their stored prefix, which
 * Excel reads as #NAME?. The function table says how each is stored; one
 * pair of functions (stored-form.ts) adds the prefix on writing and removes
 * it for showing and for HyperFormula. A typed formula Excel stores in more
 * than a prefix (LET and LAMBDA's names, a function that spills, @ and #) or
 * calling a function Excel does not have is refused, saying why, with the
 * apostrophe offered. The validator holds every written formula to the
 * stored form.
 *
 * Generated: every function of the table, typed, is stored with its prefix
 * and shown without it; every formula of the real files (Excel's own) is its
 * own stored form.
 */
import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { InvalidEditError } from '../../src/engine/common/errors';
import { validatePackage } from '../../src/engine/common/validate';
import { diffWorkbooks } from '../../src/engine/xlsx/diff';
import {
  KNOWN_FUNCTIONS,
  notStoredWhenTyped,
  PREFIXED_FUNCTIONS,
  storedPrefix,
} from '../../src/engine/xlsx/excel-functions';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { displayFormula, functionCalls, storedFormula } from '../../src/engine/xlsx/stored-form';
import { KEEP_AS_TEXT, parseUserInput } from '../../src/engine/xlsx/values';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { oneSheet } from './builders/packages';
import { buildZip } from './builders/zip';
import { isKind } from '../../src/engine/common/file-kinds';

/** A sheet S1 with keys in A1:A2 and numbers in B1:C2. */
const BOOK = buildZip(
  oneSheet(
    '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>k1</t></is></c><c r="B1"><v>3</v></c><c r="C1"><v>5</v></c></row>' +
      '<row r="2"><c r="A2" t="inlineStr"><is><t>k2</t></is></c><c r="B2"><v>4</v></c><c r="C2"><v>6</v></c></row></sheetData>',
  ),
);

/** XML text as read. */
const unescape = (text: string | undefined) =>
  text
    ?.replace(/&quot;/g, '"')
    .replace(/&gt;/g, '>')
    .replace(/&lt;/g, '<')
    .replace(/&amp;/g, '&');

/** A one-cell book whose A1 holds `formula`. */
const formulaBook = (formula: string) =>
  buildZip(
    oneSheet(`<sheetData><row r="1"><c r="A1"><f>${formula}</f><v>0</v></c></row></sheetData>`),
  );

/** What the validator says of a book holding `formula`. */
const messages = (formula: string) =>
  validatePackage(formulaBook(formula), { cells: true }).map((problem) => problem.message);

/** What D1 holds in the written file, as stored: its formula's text and its value. */
async function typed(input: string): Promise<{ formula?: string; value?: string }> {
  const out = await applyEditsDetailed(BOOK, [{ kind: 'set', sheet: 'S1', addr: 'D1', input }]);
  const zip = await JSZip.loadAsync(out.buffer);
  const xml = (await zip.file('xl/worksheets/sheet1.xml')?.async('string')) ?? '';
  const cell = /<c r="D1"[^>]*>(.*?)<\/c>/.exec(xml)?.[1] ?? '';
  return {
    formula: unescape(/<f>([^<]*)<\/f>/.exec(cell)?.[1]),
    value: unescape(/<v>([^<]*)<\/v>/.exec(cell)?.[1]),
  };
}

/** The refusal of typing `input` into D1. */
async function refusal(input: string): Promise<string> {
  const error = await applyEditsDetailed(BOOK, [
    { kind: 'set', sheet: 'S1', addr: 'D1', input },
  ]).then(
    () => undefined,
    (caught: unknown) => caught,
  );
  expect(error, input).toBeInstanceOf(InvalidEditError);
  return (error as Error).message;
}

describe('typed newer functions are stored with their prefix', () => {
  it.each([
    ['=IFS(B1>2,"big",TRUE,"small")', '_xlfn.IFS(B1>2,"big",TRUE,"small")', 'big'],
    ['=TEXTJOIN(",",TRUE,A1:A2)', '_xlfn.TEXTJOIN(",",TRUE,A1:A2)', 'k1,k2'],
    ['=MAXIFS(B1:B2,A1:A2,"k*")', '_xlfn.MAXIFS(B1:B2,A1:A2,"k*")', '4'],
    ['=XLOOKUP("k2",A1:A2,B1:B2)', '_xlfn.XLOOKUP("k2",A1:A2,B1:B2)', '4'],
    ['=STDEV.S(B1:B2)', '_xlfn.STDEV.S(B1:B2)', '0.707106781186548'],
    ['=IFNA(B1,0)', '_xlfn.IFNA(B1,0)', '3'],
    ['=SWITCH(B1,3,"three","other")', '_xlfn.SWITCH(B1,3,"three","other")', 'three'],
    ['=DAYS(B2,B1)', '_xlfn.DAYS(B2,B1)', '1'],
    ['=ceiling.math(B1/2)', '_xlfn.CEILING.MATH(B1/2)', '2'],
    ['=SUM(B1:B2)+IFNA(B1,0)', 'SUM(B1:B2)+_xlfn.IFNA(B1,0)', '10'],
    // typed already stored, or with a wrong prefix: as Excel stores it, once
    ['=_xlfn.IFS(B1>2,1,TRUE,0)', '_xlfn.IFS(B1>2,1,TRUE,0)', '1'],
    ['=_xlfn.SUM(B1:B2)', 'SUM(B1:B2)', '7'],
  ])('%s is written as %s and computed', async (input, formula, value) => {
    expect(await typed(input)).toEqual({ formula, value });
  });

  it('CONCAT, which the engine cannot compute, is stored right and marked', async () => {
    const out = await applyEditsDetailed(BOOK, [
      { kind: 'set', sheet: 'S1', addr: 'D1', input: '=CONCAT(A1:A2)' },
    ]);
    expect(out.notRecalculated).toEqual(["'S1'!D1"]);
    expect((await typed('=CONCAT(A1:A2)')).formula).toBe('_xlfn.CONCAT(A1:A2)');
  });
});

describe('a typed formula that needs more than a prefix, or calls no function Excel has, is refused', () => {
  it.each([
    ['=FOO(1)', 'calls FOO, which is not a function Excel has'],
    ['=_xludf.MYFN(1)', 'is not a function Excel has'],
    ['=LET(x,B1,x*2)', 'calls LET: Excel stores the names a LET or a LAMBDA defines'],
    ['=MAP(B1:B2,LAMBDA(v,v*2))', 'calls MAP'],
    ['=SEQUENCE(2)', 'calls SEQUENCE: it returns several values'],
    ['=SUM(FILTER(B1:B2,B1:B2>3))', 'calls FILTER'],
    ['=TRANSPOSE(B1:B2)', 'returns several values (it spills into the cells beside)'],
    ['=XLOOKUP("k2",A1:A2,B1:C2)', 'returns several values (it spills into the cells beside)'],
    ['=B1:B2*2', 'reads the range B1:B2 where one value is expected'],
    ['=S1!B1:C1', 'reads the range B1:C1 where one value is expected'],
    ['=@B1:B2', 'uses @'],
    ['=SUM(D5#)', 'uses a spill reference (#)'],
  ])('%s', async (input, why) => {
    const message = await refusal(input);
    expect(message).toContain(why);
    expect(message).toContain(KEEP_AS_TEXT);
  });

  it.each(['=SUM(B1:B2)', '=B1:B1*2', '=IFERROR(1/0,#N/A)', '=XLOOKUP("k2",A1:A2,B1:B2)'])(
    '%s is not refused',
    async (input) => {
      await expect(typed(input)).resolves.toMatchObject({ formula: expect.any(String) });
    },
  );
});

describe('generated over the function table', () => {
  it('every function Excel has, typed, is stored with the prefix the table gives it and shown without', () => {
    const seen: string[] = [];
    for (const name of KNOWN_FUNCTIONS) {
      const display = `${name}(A1)+1`;
      const stored = storedFormula(display);
      expect(stored, name).toBe(`${storedPrefix(name)}${name}(A1)+1`);
      expect(displayFormula(stored), name).toBe(display);
      expect(storedFormula(stored), name).toBe(stored);
      expect(storedFormula(name.toLowerCase() + '(A1)'), name).toBe(
        storedPrefix(name) ? `${storedPrefix(name)}${name}(A1)` : name.toLowerCase() + '(A1)',
      );
      const parsed = parseUserInput(`=${display}`);
      if (notStoredWhenTyped(name)) expect(parsed.refused, name).toBeDefined();
      else expect(parsed, name).toEqual({ formula: stored, value: null });
      if (storedPrefix(name)) seen.push(name);
    }
    // FILTER and SORT take two prefixes; every prefixed function is one Excel has
    expect(storedPrefix('FILTER')).toBe('_xlfn._xlws.');
    expect(storedPrefix('SORT')).toBe('_xlfn._xlws.');
    expect(seen.length).toBe(PREFIXED_FUNCTIONS.size);
    expect(seen.length).toBeGreaterThan(150);
  });

  it('a prefix is never added inside a string, a sheet name or a table reference', () => {
    expect(storedFormula('IFS(A1,"IFS(1)",TRUE,0)')).toBe('_xlfn.IFS(A1,"IFS(1)",TRUE,0)');
    expect(storedFormula("'IFNA(x'!A1+IFNA(B1,0)")).toBe("'IFNA(x'!A1+_xlfn.IFNA(B1,0)");
    expect(storedFormula('SUM(T[IFS(a)])+DAYS(A1,B1)')).toBe('SUM(T[IFS(a)])+_xlfn.DAYS(A1,B1)');
  });

  it('every formula in the real files is its own stored form (Excel’s evidence)', async () => {
    const dir = join(__dirname, '../fixtures/real/xlsx');
    const prefixed = new Set<string>();
    let formulas = 0;
    for (const name of readdirSync(dir).filter((file) => isKind(file, 'xlsx'))) {
      const zip = await JSZip.loadAsync(readFileSync(join(dir, name)));
      for (const part of Object.keys(zip.files).filter((file) => file.endsWith('.xml'))) {
        const xml = (await zip.file(part)?.async('string')) ?? '';
        for (const match of xml.matchAll(
          /<(?:\w+:)?(?:f|formula|formula1|formula2|definedName)\b[^>]*>([^<]+)</g,
        )) {
          const formula = match[1]
            .replace(/&quot;/g, '"')
            .replace(/&lt;/g, '<')
            .replace(/&gt;/g, '>')
            .replace(/&apos;/g, "'")
            .replace(/&amp;/g, '&');
          formulas++;
          expect(storedFormula(displayFormula(formula)), `${name} ${part}: ${formula}`).toBe(
            formula,
          );
          for (const call of functionCalls(formula))
            if (/^_xl/i.test(formula.slice(call.start, call.end))) prefixed.add(call.name);
        }
      }
    }
    expect(formulas).toBeGreaterThan(1400);
    // the prefixed functions Excel's own files hold here
    expect([...prefixed].toSorted()).toEqual(['XLOOKUP', 'XMATCH']);
  });
});

describe('shown and checked in the stored form', () => {
  it('a change list shows a formula without its prefix', async () => {
    const before = await parseXlsx(BOOK);
    const edited = await applyEditsDetailed(BOOK, [
      { kind: 'set', sheet: 'S1', addr: 'C2', input: '=IFNA(B1,0)' },
    ]);
    const after = await parseXlsx(edited.buffer);
    expect(after.sheets[0].cells['2:3']?.formula).toBe('_xlfn.IFNA(B1,0)');
    const changes = diffWorkbooks(before, after).sheets.flatMap((sheet) => sheet.changes);
    expect(changes.map((change) => [change.newAddr, change.after?.formula])).toEqual([
      ['C2', 'IFNA(B1,0)'],
    ]);
  });

  it('the validator finds a written formula without its prefix', () => {
    expect(messages('_xlfn.IFS(TRUE,1)')).toEqual([]);
    expect(messages('SUM(1,2)')).toEqual([]);
    expect(messages('IFS(TRUE,1)').join(' ')).toContain(
      'a formula calls IFS without the prefix Excel stores it with (_xlfn.IFS)',
    );
    expect(messages('FILTER(A2:A3,TRUE)').join(' ')).toContain('_xlfn._xlws.FILTER');
  });
});
