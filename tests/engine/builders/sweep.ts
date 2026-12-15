/**
 * The fast-forward sweep (sixth review, guard G). If Main did not change, a
 * merge gives back the draft: merge(base, Main = base, draft) is the draft,
 * or each difference is a named loss. Drafts are made by mutation from real
 * files: for each one, one mutation per distinct (part type, element,
 * attribute) it holds, each relationship to an outside target changed, and
 * one element of each kind that comes in a list removed and one doubled. The
 * mutated value must be in the merged file, or the merge must say what it
 * did not carry (`lost`), or refuse (a failed self-check, a write that
 * stops). The mirror, where only Main changed, must give back Main.
 *
 * It needs no list of what the merge might forget: whatever a real file
 * holds is mutated. What is left out is said here, each with its reason.
 */
import JSZip from 'jszip';
import { canonicalXml } from '../../../src/engine/common/canonical-xml';
import { validatePackage } from '../../../src/engine/common/validate';
import { diffDocs, type DocDiff } from '../../../src/engine/docx/diff';
import { docxEngine } from '../../../src/engine/docx/engine';
import { parseDocx, type DocModel } from '../../../src/engine/docx/parse';
import { diffWorkbooks, type WorkbookDiff } from '../../../src/engine/xlsx/diff';
import { xlsxEngine } from '../../../src/engine/xlsx/engine';
import { parseXlsx } from '../../../src/engine/xlsx/parse';
import type { WorkbookModel } from '../../../src/engine/xlsx/types';

export type Kind = 'xlsx' | 'docx';

export interface Mutation {
  /** what was changed, as part type, element and attribute (or what was done to the element) */
  key: string;
  part: string;
  element: string;
  /** an attribute changed: its name and new value, as written */
  attribute?: { name: string; value: string };
  /** an element removed or doubled: how many of its kind the part then holds */
  count?: number;
  bytes: Buffer;
}

export type Outcome =
  /** the mutated file was refused by the reader: not a draft a person could upload */
  | 'invalid'
  /** the mutated file is one Excel or Word would repair on opening (the validator says so): not a draft either */
  /** the change is in the merged file */
  | 'carried'
  /** the merge named what it did not carry */
  | 'named'
  /** the merge refused to write: a failed self-check, or a write that stopped */
  | 'refused'
  /** the change is not in the merged file, and nothing said so */
  | 'silent';

/**
 * Parts not mutated: the content types and the package's own relationships
 * hold the package together (a mutation breaks it, which the reader refuses
 * or the validator finds); the calculation chain and the shared strings are
 * caches the writer rebuilds; thumbnails and binaries have no attributes.
 */
const SKIPPED_PART =
  /^(\[Content_Types\]\.xml|_rels\/\.rels|xl\/calcChain\.xml|xl\/sharedStrings\.xml)$/i;

/**
 * Elements not mutated: the application's own record of itself (the version
 * that saved, the last save's id, the folder it was saved in) and the
 * windows open, which the merge leaves as Main has them by design
 * (xlsx/unmodelled.ts, WORKBOOK_MODELLED); a sheet's selection and pane, view
 * state the same; the markup-compatibility wrapper (mc:Choice), whose
 * `Requires` names a namespace, not content.
 */
const SKIPPED_ELEMENT =
  /^(fileVersion|revisionPtr|workbookView|fileRecoveryPr|absPath|selection|pane|Choice|calcPr@calcId|fonts@x14ac:knownFonts|sheet@sheetId|modified|lastModifiedBy|revision|lastPrinted|TotalTime|Pages|Words|Characters|CharactersWithSpaces|Lines|Paragraphs|Application|AppVersion|HeadingPairs|TitlesOfParts|rsids|rsid|rsidRoot|proofState|zoom)$/;

/**
 * The lists Word and Excel write in the application properties on every
 * save (the sheet or heading titles and their counts): what the file holds,
 * counted again, not a change anyone makes.
 */
const APP_PROPERTIES = /^docProps\/app\.xml$/;
const SAVED_LISTS = /^(vector|variant|lpstr|i4)$/;

/**
 * Attributes not mutated: namespace declarations; ids that tie parts
 * together (r:id, a relationship's Id), which a mutation breaks; positions
 * (r, ref, sqref, spans, a cell's address), which the cell model owns and the
 * cell sweeps test; counts the writer recomputes; view state the merge
 * ignores by design (the selected cell, the scroll position, the active
 * tab); the revision ids Word writes on every save. A sheet's sheetId is an
 * id of this kind (`sheet@sheetId` above).
 */
const SKIPPED_ATTRIBUTE =
  /^(xmlns(:.*)?|mc:Ignorable|(\w+:)?(id|embed|link|pict|uid)|Id|r|ref|sqref|spans|count|uniqueCount|activeCell|topLeftCell|tabSelected|activePane|activeTab|firstSheet|w:rsid\w*|w14:paraId|w14:textId|xr\d*:\w+|x14ac:dyDescent)$/;

/** A value changed so it reads as a value of the same kind. */
function changed(value: string): string | null {
  if (value === '') return null;
  if (value === '0') return '1';
  if (value === '1') return '0';
  if (value === 'true') return 'false';
  if (value === 'false') return 'true';
  if (/^-?\d+$/.test(value)) return String(Number(value) + 1);
  if (/^-?\d*\.\d+$/.test(value)) return String(Number(value) * 2);
  if (/^[0-9A-F]{6,8}$/.test(value)) return value.slice(0, -1) + (value.endsWith('0') ? '1' : '0');
  // a cell or range address: a position, which the cell sweeps own
  if (/^\$?[A-Z]{1,3}\$?\d+(:\$?[A-Z]{1,3}\$?\d+)?$/.test(value)) return null;
  return `${value}Q`;
}

const TAG = /<([A-Za-z_][\w.-]*:)?([A-Za-z_][\w.-]*)((?:\s+[^\s=/>]+\s*=\s*"[^"]*")*)\s*(\/?)>/g;
const ATTRIBUTE = /\s([^\s=/>]+)\s*=\s*"([^"]*)"/g;

/** The element starting at `start` (its tag `tag`), to the end of its end tag. */
function elementEnd(xml: string, start: number, tag: string, name: string): number {
  if (tag.endsWith('/>')) return start + tag.length;
  const pattern = new RegExp(`<(/?)${name.replace(/[.]/g, '\\.')}\\b[^>]*?(/?)>`, 'g');
  pattern.lastIndex = start + tag.length;
  let depth = 1;
  for (let match = pattern.exec(xml); match; match = pattern.exec(xml)) {
    if (match[1]) depth--;
    else if (!match[2]) depth++;
    if (depth === 0) return match.index + match[0].length;
  }
  return -1;
}

/** Every mutation of one file. */
export async function mutations(bytes: Buffer): Promise<Mutation[]> {
  const zip = await JSZip.loadAsync(bytes);
  const out: Mutation[] = [];
  const seen = new Set<string>();
  const write = async (part: string, xml: string): Promise<Buffer> => {
    const copy = await JSZip.loadAsync(bytes);
    copy.file(part, xml);
    return copy.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
  };
  for (const part of Object.keys(zip.files).toSorted()) {
    if (zip.files[part].dir || SKIPPED_PART.test(part) || !/\.(xml|rels)$/i.test(part)) continue;
    const xml = (await zip.file(part)?.async('string')) ?? '';
    const type = part.replace(/\d+/g, 'N');
    // a relationship to a target outside the file: where it points
    if (part.endsWith('.rels')) {
      for (const match of xml.matchAll(/<Relationship\b[^>]*TargetMode="External"[^>]*>/g)) {
        const target = /Target="([^"]*)"/.exec(match[0])?.[1] ?? '';
        const key = `${type} Relationship Target (outside)`;
        if (seen.has(key) || !target) continue;
        seen.add(key);
        const value = `${target}Q`;
        const tag = match[0].replace(`Target="${target}"`, `Target="${value}"`);
        out.push({
          key,
          part,
          element: 'Relationship',
          attribute: { name: 'Target', value },
          bytes: await write(part, xml.replace(match[0], tag)),
        });
      }
      continue;
    }
    const counts = new Map<string, number>();
    for (const match of xml.matchAll(TAG)) counts.set(match[2], (counts.get(match[2]) ?? 0) + 1);
    let root = true;
    for (const match of xml.matchAll(TAG)) {
      const [tag, prefix = '', name, attributes] = match;
      const start = match.index ?? 0;
      if (root) {
        root = false;
        continue;
      }
      if (SKIPPED_ELEMENT.test(name) || (APP_PROPERTIES.test(part) && SAVED_LISTS.test(name)))
        continue;
      for (const attribute of attributes.matchAll(ATTRIBUTE)) {
        const [whole, attributeName, value] = attribute;
        if (
          SKIPPED_ATTRIBUTE.test(attributeName) ||
          SKIPPED_ELEMENT.test(`${name}@${attributeName}`)
        )
          continue;
        const key = `${type} ${name} ${attributeName}`;
        if (seen.has(key)) continue;
        const next = changed(value);
        if (next === null) continue;
        seen.add(key);
        const mutatedTag = tag.replace(whole, whole.replace(`"${value}"`, `"${next}"`));
        out.push({
          key,
          part,
          element: name,
          attribute: { name: attributeName, value: next },
          bytes: await write(
            part,
            xml.slice(0, start) + mutatedTag + xml.slice(start + tag.length),
          ),
        });
      }
      // an element of a list: one removed, one doubled
      // an element with nothing in it, removed or written twice, changes nothing a reader sees
      const bare = tag.endsWith('/>') && !attributes.trim();
      const many = (counts.get(name) ?? 0) >= 2 && !bare;
      for (const action of ['removed', 'doubled'] as const) {
        const key = `${type} ${name} (${action})`;
        if (!many || seen.has(key)) continue;
        const end = elementEnd(xml, start, tag, `${prefix}${name}`);
        if (end < 0) continue;
        seen.add(key);
        const element = xml.slice(start, end);
        out.push({
          key,
          part,
          element: name,
          count: (counts.get(name) ?? 0) + (action === 'removed' ? -1 : 1),
          bytes: await write(
            part,
            xml.slice(0, start) + (action === 'removed' ? '' : element + element) + xml.slice(end),
          ),
        });
      }
    }
  }
  return out;
}

const escapeRegExp = (text: string): string => text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

/** What a person would call a change between two workbooks: anything but values Excel recalculates. */
export function workbookEdits(diff: WorkbookDiff): string[] {
  const out: string[] = [];
  for (const sheet of diff.sheets) {
    const name = sheet.newName ?? sheet.oldName ?? '';
    if (['added', 'removed', 'renamed'].includes(sheet.status))
      out.push(`${name}: ${sheet.status}`);
    for (const change of sheet.changes)
      if (change.type !== 'recalc')
        out.push(
          `${name}!${change.newR ?? change.oldR}:${change.newC ?? change.oldC} ${change.type}`,
        );
    for (const structural of sheet.structural) out.push(`${name}: ${structural.kind}`);
  }
  for (const [key, value] of Object.entries(diff))
    if (
      !['sheets', 'counts', 'summary', 'notices', 'notRecalculated', 'alsoDifferent'].includes(
        key,
      ) &&
      Array.isArray(value)
    )
      for (const item of value as Array<{ kind: string; label: string }>)
        out.push(`${item.kind} ${item.label}`);
  for (const what of diff.alsoDifferent ?? []) out.push(`also different: ${what}`);
  return out;
}

/** The same for documents. */
export function documentEdits(diff: DocDiff): string[] {
  const out = diff.blocks
    .filter((block) => block.status !== 'same')
    .map((block) => `block ${block.status}`);
  for (const item of [...(diff.headersFooters ?? []), ...(diff.notes ?? [])])
    out.push(`${item.kind} ${item.label}`);
  return out;
}

/**
 * Mutations of what the cell model holds (a cell's elements, its type and
 * style, a row's presence): the merged file holds them when it reads as the
 * wanted file does, whatever its bytes.
 */
const MODELLED =
  /^xl\/worksheets\/sheetN\.xml (c|v|f|is|t|r|rPh|row \(removed\)|row \(doubled\))(?=\s|$)(?! cm)/;

/** The styles part's numbered lists, and the item of each. */
const STYLE_LISTS: Array<[string, string]> = [
  ['numFmts', 'numFmt'],
  ['fonts', 'font'],
  ['fills', 'fill'],
  ['borders', 'border'],
  ['cellStyleXfs', 'xf'],
  ['cellXfs', 'xf'],
  ['dxfs', 'dxf'],
];

/** A styles part as items by list (a number format by its code: it is imported under the next free number) and the rest. */
function styleItemsOf(xml: string): { items: Map<string, Set<string>>; rest: string } {
  const items = new Map<string, Set<string>>();
  let rest = xml;
  for (const [list, tag] of STYLE_LISTS) {
    const block =
      new RegExp(`<(?:\\w+:)?${list}\\b[^>]*?(?:/>|>[\\s\\S]*?</(?:\\w+:)?${list}>)`).exec(
        xml,
      )?.[0] ?? '';
    rest = rest.replace(block, '');
    const found = new Set<string>();
    for (const match of block.matchAll(
      new RegExp(`<(?:\\w+:)?${tag}\\b[^>]*?(?:/>|>[\\s\\S]*?</(?:\\w+:)?${tag}>)`, 'g'),
    ))
      found.add(
        canonicalXml(tag === 'numFmt' ? match[0].replace(/\snumFmtId="\d+"/, '') : match[0]),
      );
    items.set(list, found);
  }
  return { items, rest: canonicalXml(rest) };
}

/** A package's styles part as items by list. */
const stylesOf = async (bytes: Buffer) =>
  styleItemsOf((await (await JSZip.loadAsync(bytes)).file(STYLES)?.async('string')) ?? '');

/**
 * A styles mutation the merge carried by value: the cells' formats read as
 * wanted (the model says so), every list item the mutated side has that base
 * has not is in the merged file (a cell's new font, or one no cell uses, is
 * there), and what is not in a list is as wanted. Base's items the merged
 * file keeps beside them change nothing a cell shows.
 */
async function stylesCarried(written: Buffer, wantedBytes: Buffer, base: Buffer): Promise<boolean> {
  const [b, w, r] = await Promise.all([stylesOf(base), stylesOf(wantedBytes), stylesOf(written)]);
  if (w.rest !== r.rest) return false;
  for (const [list, items] of w.items)
    for (const item of items)
      if (!b.items.get(list)?.has(item) && !r.items.get(list)?.has(item)) return false;
  return true;
}

const STYLES = 'xl/styles.xml';

/** Whether the merged file holds the mutation. */
async function holds(
  written: Buffer,
  mutation: Mutation,
  wanted: unknown,
  read: unknown,
  base?: Buffer,
): Promise<boolean> {
  if (wanted !== undefined && read !== undefined) {
    const edits =
      'sheets' in (wanted as object)
        ? workbookEdits(diffWorkbooks(wanted as WorkbookModel, read as WorkbookModel))
        : documentEdits(diffDocs(wanted as DocModel, read as DocModel));
    // the comment boxes, which every writer writes afresh from the notes (as the self-check skips them)
    if (edits.some((edit) => !COMMENT_BOXES.test(edit))) return false;
    if (MODELLED.test(mutation.key)) return true;
    if (mutation.part === STYLES && base && (await stylesCarried(written, mutation.bytes, base)))
      return true;
  }
  const xml = (await (await JSZip.loadAsync(written)).file(mutation.part)?.async('string')) ?? '';
  const element = `<(?:[\\w.-]+:)?${escapeRegExp(mutation.element)}\\b`;
  if (mutation.attribute) {
    const local = mutation.attribute.name.replace(/^[\w.-]+:/, '');
    return new RegExp(
      `${element}[^>]*\\s(?:[\\w.-]+:)?${escapeRegExp(local)}="${escapeRegExp(mutation.attribute.value)}"`,
    ).test(xml);
  }
  const count = (xml.match(new RegExp(`${element}[\\s/>]`, 'g')) ?? []).length;
  return count === mutation.count;
}

/** The comparison's phrase for a sheet's comment-box drawing. */
const COMMENT_BOXES =
  /^also different: the comment box or form control drawing xl\/drawings\/[^ ]+\.vml on /;

/** A validator problem as compared between files. */
const key = (problem: { where: string; message: string }): string =>
  `${problem.where}|${problem.message}`;

/**
 * One merge of the sweep: the mutation as the draft against Main = base, or
 * (`mirror`) as Main against a draft = base. What became of it.
 */
export async function sweepOne(
  kind: Kind,
  base: Buffer,
  mutation: Mutation,
  mirror = false,
): Promise<{ outcome: Outcome; said?: string }> {
  const [main, draft] = mirror ? [mutation.bytes, base] : [base, mutation.bytes];
  const before = new Set(validatePackage(base, { cells: true }).map(key));
  try {
    if (
      validatePackage(mutation.bytes, { cells: true }).some((problem) => !before.has(key(problem)))
    )
      return { outcome: 'invalid' };
  } catch {
    return { outcome: 'invalid' };
  }
  try {
    if (kind === 'xlsx') {
      const [b, m, d] = await Promise.all([parseXlsx(base), parseXlsx(main), parseXlsx(draft)]);
      return await settle(xlsxEngine.merge(b, m, d, {}), parseXlsx);
    }
    const [b, m, d] = await Promise.all([parseDocx(base), parseDocx(main), parseDocx(draft)]);
    return await settle(docxEngine.merge(b, m, d, {}), parseDocx);
  } catch (error) {
    const name = (error as Error).name;
    if (name === 'InvalidFileError' || name === 'EngineLimitError') return { outcome: 'invalid' };
    return { outcome: 'refused', said: (error as Error).message };
  }

  async function settle<M>(
    result: {
      unresolved: unknown[];
      write: (sources: { base: Buffer; main: Buffer; branch: Buffer }) => Promise<{
        buffer: Buffer;
        lost?: string[];
      }>;
      selfCheck: (written: M) => { ok: boolean; residue: string[]; notCarried?: string[] };
    },
    parse: (buffer: Buffer) => Promise<M>,
  ): Promise<{ outcome: Outcome; said?: string }> {
    if (result.unresolved.length) return { outcome: 'refused', said: 'conflicts' };
    const written = await result.write({ base, main, branch: draft });
    const read = await parse(written.buffer);
    const wanted = await parse(mutation.bytes);
    if (await holds(written.buffer, mutation, wanted, read, base)) return { outcome: 'carried' };
    if (written.lost?.length) return { outcome: 'named', said: written.lost.join(' ') };
    const check = result.selfCheck(read);
    if (!check.ok) return { outcome: 'refused', said: check.residue.join(' ') };
    // what the comparison of the merged file with both sides named (round 11)
    if (check.notCarried?.length) return { outcome: 'named', said: check.notCarried.join(' ') };
    return { outcome: 'silent' };
  }
}
