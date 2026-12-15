/**
 * A comparison says "No changes" only of two files alike in all but noise
 * (the tenth review, must 4): completeness by construction, guarded by
 * mutation. Every real file, and the sweep's mutations of a few, are changed
 * at random, one place at a time: an attribute's value, the text of an
 * element, an element taken out, or a binary part's bytes. Each changed file
 * is refused (the reader or the validator), or compared with its original and
 * found different, or changed only where a named rule says a change is no
 * difference: the noise every save makes, the caches a file keeps, and what
 * no reader sees (docs/limitations.md, "What a comparison leaves out"). The
 * rules each change fell under are printed.
 */
import { readdirSync, readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { validatePackage } from '../../src/engine/common/validate';
import { docxEngine } from '../../src/engine/docx/engine';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { mutations, type Mutation } from './builders/sweep';
import { isKind } from '../../src/engine/common/file-kinds';

type Kind = 'xlsx' | 'docx';

interface Change {
  part: string;
  /** the elements around the place changed, outermost first (an attribute's own element last) */
  within: string[];
  /** the attribute changed, or the element taken out */
  name?: string;
  how: 'attribute' | 'text' | 'element' | 'bytes';
  /** the part before the change */
  xml: string;
  /** where in it */
  at: number;
  bytes: Buffer;
}

/** A small seeded generator, so a failure is the same failure each run. */
function generator(seed: number): () => number {
  let state = seed;
  return () => {
    state = (state + 0x6d2b79f5) | 0;
    let t = Math.imul(state ^ (state >>> 15), 1 | state);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

/** The elements open at `at` in `xml`, outermost first. */
function within(xml: string, at: number): string[] {
  const open: string[] = [];
  const tag = /<(\/?)([A-Za-z_][\w.:-]*)\b[^>]*?(\/?)>/g;
  for (let match = tag.exec(xml); match && match.index < at; match = tag.exec(xml)) {
    if (match.index + match[0].length > at) {
      // inside this tag: an attribute of it
      open.push(match[2]);
      break;
    }
    if (match[1]) open.pop();
    else if (!match[3]) open.push(match[2]);
  }
  return open;
}

/** A value changed so that it says something else: a number one more, a flag turned, text added to. */
function changed(value: string): string {
  if (/^-?\d+(\.\d+)?$/.test(value)) return String(Number(value) + 1);
  if (value === 'true' || value === '1') return value === 'true' ? 'false' : '0';
  if (value === 'false' || value === '0') return value === 'false' ? 'true' : '1';
  return `${value}x`;
}

/** Parts not changed here: the package's own lists, which a change breaks (the sweep skips them too). */
const KEPT = /^(\[Content_Types\]\.xml|.*\.rels)$/i;

async function randomChanges(
  bytes: Buffer,
  count: number,
  random: () => number,
): Promise<Change[]> {
  const zip = await JSZip.loadAsync(bytes);
  const parts = Object.keys(zip.files)
    .filter((name) => !zip.files[name].dir && !KEPT.test(name))
    .toSorted();
  const pick = <T>(list: T[]): T => list[Math.floor(random() * list.length)];
  const out: Change[] = [];
  for (let tries = 0; tries < count * 5 && out.length < count; tries++) {
    const part = pick(parts);
    const copy = await JSZip.loadAsync(bytes);
    const write = async (): Promise<Buffer> =>
      copy.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
    if (!/\.(xml|vml)$/i.test(part)) {
      const content = Buffer.from(await zip.files[part].async('nodebuffer'));
      if (!content.length) continue;
      content[Math.floor(random() * content.length)] ^= 0x55;
      copy.file(part, content);
      out.push({ part, within: [], how: 'bytes', xml: '', at: 0, bytes: await write() });
      continue;
    }
    const xml = await zip.files[part].async('string');
    const how = pick(['attribute', 'attribute', 'text', 'element'] as const);
    const found: Array<{ at: number; old: string; name: string | undefined }> =
      how === 'attribute'
        ? [...xml.matchAll(/<[A-Za-z_][\w.:-]*\b[^>]*?\s([\w:.-]+)="([^"]*)"/g)]
            .filter((match) => !match[1].startsWith('xmlns'))
            .map((match) => ({
              at: (match.index ?? 0) + match[0].length - match[2].length - 1,
              old: match[2],
              name: match[1],
            }))
        : how === 'text'
          ? [...xml.matchAll(/>([^<]*[^\s<][^<]*)<\//g)].map((match) => ({
              at: (match.index ?? 0) + 1,
              old: match[1],
              name: undefined,
            }))
          : [...xml.matchAll(/<([A-Za-z_][\w.:-]*)\b[^>]*\/>/g)].map((match) => ({
              at: match.index ?? 0,
              old: match[0],
              name: match[1],
            }));
    if (!found.length) continue;
    const place = pick(found);
    const next = how === 'element' ? '' : changed(place.old);
    copy.file(part, xml.slice(0, place.at) + next + xml.slice(place.at + place.old.length));
    const around = within(xml, how === 'element' ? place.at : place.at);
    out.push({
      part,
      within: how === 'element' ? [...around, place.name ?? ''] : around,
      ...(place.name ? { name: place.name } : {}),
      how,
      xml,
      at: place.at,
      bytes: await write(),
    });
  }
  return out;
}

const local = (name: string): string => name.replace(/^.*:/, '');
/** Whether the calculation settings taken out held only the calculating version and the request to recalculate. */
function calcMarksOnly(change: Change): boolean {
  const tag = /<(?:\w+:)?calcPr\b([^>]*?)\/?>/.exec(change.xml)?.[1] ?? '';
  return tag.replace(/\s(calcId|fullCalcOnLoad)="[^"]*"/g, '').trim() === '';
}

const inside = (change: Change, names: RegExp): boolean =>
  change.within.some((name) => names.test(local(name)));

/** The cell formats, fonts, fills, borders and number formats some cell, row or column uses. */
async function usedStyles(bytes: Buffer): Promise<Record<string, Set<number>>> {
  const zip = await JSZip.loadAsync(bytes);
  const styles = (await zip.file('xl/styles.xml')?.async('string')) ?? '';
  const xfs = new Set([0]);
  for (const name of Object.keys(zip.files).filter((n) => /^xl\/worksheets\/[^/]+\.xml$/.test(n))) {
    const sheet = (await zip.files[name].async('string')) ?? '';
    for (const match of sheet.matchAll(/<(?:\w+:)?(?:c|row)\b[^>]*\ss="(\d+)"/g))
      xfs.add(Number(match[1]));
    for (const match of sheet.matchAll(/<(?:\w+:)?col\b[^>]*\sstyle="(\d+)"/g))
      xfs.add(Number(match[1]));
  }
  const list = /<(?:\w+:)?cellXfs\b[^>]*>([\s\S]*?)<\/(?:\w+:)?cellXfs>/.exec(styles)?.[1] ?? '';
  const used: Record<string, Set<number>> = {
    cellXfs: xfs,
    fonts: new Set(),
    fills: new Set(),
    borders: new Set(),
    numFmts: new Set(),
    // the cell formats that say what the first (the default) says, but which parts to apply
    plain: new Set(),
  };
  const written = [...list.matchAll(/<(?:\w+:)?xf\b[^>]*?(?:\/>|>[\s\S]*?<\/(?:\w+:)?xf>)/g)].map(
    (match) => match[0].replace(/\sapply\w+="[^"]*"/g, '').replace(/\s*\/?>$/, ''),
  );
  for (const [index, xf] of written.entries()) if (xf === written[0]) used.plain.add(index);
  [...list.matchAll(/<(?:\w+:)?xf\b[^>]*>/g)].forEach((match, index) => {
    if (!xfs.has(index)) return;
    const get = (name: string): number =>
      Number(new RegExp(`\\s${name}="(\\d+)"`).exec(match[0])?.[1] ?? 0);
    used.fonts.add(get('fontId'));
    used.fills.add(get('fillId'));
    used.borders.add(get('borderId'));
    used.numFmts.add(get('numFmtId'));
  });
  return used;
}

/** A sweep's mutation as a change: where its part first differs from the original's. */
async function sweepChange(bytes: Buffer, mutation: Mutation): Promise<Change> {
  const xml = (await (await JSZip.loadAsync(bytes)).file(mutation.part)?.async('string')) ?? '';
  const next =
    (await (await JSZip.loadAsync(mutation.bytes)).file(mutation.part)?.async('string')) ?? '';
  let at = 0;
  while (at < xml.length && xml[at] === next[at]) at++;
  // back to the start of the tag, or the name of the attribute, the difference is in
  const around = within(xml, at);
  return {
    part: mutation.part,
    within: mutation.attribute ? around : [...around, mutation.element],
    ...(mutation.attribute ? { name: mutation.attribute.name } : {}),
    how: mutation.attribute ? 'attribute' : 'element',
    xml,
    at,
    bytes: mutation.bytes,
  };
}

/** Which entry of a styles list holds `at`: the list's name and the entry's number (by id for numFmts). */
function styleEntry(xml: string, at: number): { list: string; index: number } | undefined {
  for (const [list, item] of [
    ['cellXfs', 'xf'],
    ['fonts', 'font'],
    ['fills', 'fill'],
    ['borders', 'border'],
    ['numFmts', 'numFmt'],
  ] as const) {
    const block = new RegExp(`<(?:\\w+:)?${list}\\b[^>]*>([\\s\\S]*?)</(?:\\w+:)?${list}>`).exec(
      xml,
    );
    if (!block || at < block.index || at > block.index + block[0].length) continue;
    const items = new RegExp(
      `<(?:\\w+:)?${item}\\b[^>]*?(?:/>|>[\\s\\S]*?</(?:\\w+:)?${item}>)`,
      'g',
    );
    let index = 0;
    for (const match of block[0].matchAll(items)) {
      const start = block.index + (match.index ?? 0);
      if (at >= start && at <= start + match[0].length)
        return {
          list,
          index: list === 'numFmts' ? Number(/numFmtId="(\d+)"/.exec(match[0])?.[1]) : index,
        };
      index++;
    }
    return { list, index: -1 };
  }
  return undefined;
}

/** Whether a change is to Word's hidden bookmark at the place last edited, its start or its end. */
function isGoBack(c: Change): boolean {
  const tag = c.xml.slice(c.xml.lastIndexOf('<', c.at), c.xml.indexOf('>', c.at) + 1);
  if (/w:name="_GoBack"/.test(tag)) return true;
  const id = /w:id="([^"]*)"/.exec(tag)?.[1];
  return (
    id !== undefined &&
    [...c.xml.matchAll(/<w:bookmarkStart\b[^>]*>/g)].some(
      (start) => start[0].includes(`w:id="${id}"`) && start[0].includes('w:name="_GoBack"'),
    )
  );
}

/**
 * The rules under which a change leaves a comparison empty, by name: the
 * noise list in docs/limitations.md, and what a reader cannot see.
 */
const SILENT: Array<[string, (change: Change, used: Record<string, Set<number>>) => boolean]> = [
  [
    'the time the file was first and last saved, and the author and revision of the last save',
    (c) =>
      /^docProps\/core\.xml$/.test(c.part) &&
      inside(c, /^(created|modified|lastModifiedBy|revision|lastPrinted)$/),
  ],
  [
    'the application’s statistics and version',
    (c) =>
      /^docProps\/app\.xml$/.test(c.part) &&
      inside(
        c,
        /^(TotalTime|Pages|Words|Characters|CharactersWithSpaces|Lines|Paragraphs|Application|AppVersion|HeadingPairs|TitlesOfParts|DocSecurity)$/,
      ),
  ],
  [
    'revision ids',
    (c) =>
      /^(rsid\w*|paraId|textId|uid|revisionPtr)$/.test(local(c.name ?? '')) ||
      inside(c, /^(rsids|revisionPtr)$/),
  ],
  [
    'where the window and the cursor were',
    (c) =>
      inside(c, /^(bookViews|selection|zoom|proofState)$/) ||
      // Word's hidden bookmark at the place last edited
      (inside(c, /^bookmark(Start|End)$/) && isGoBack(c)) ||
      (inside(c, /^sheetView$/) &&
        /^(topLeftCell|tabSelected|activeCell|activePane)$/.test(c.name ?? '')),
  ],
  [
    'the calculation chain, and the version that last calculated',
    (c) =>
      /^xl\/calcChain\.xml$/.test(c.part) ||
      inside(c, /^fileVersion$/) ||
      (inside(c, /^calcPr$/) && /^(calcId|fullCalcOnLoad)$/.test(c.name ?? '')) ||
      // the settings element taken out when it says nothing else
      (c.how === 'element' && local(c.name ?? '') === 'calcPr' && calcMarksOnly(c)),
  ],
  [
    'where the file was saved (and the wrapper Excel writes it in)',
    (c) =>
      inside(c, /^absPath$/) ||
      (c.part === 'xl/workbook.xml' &&
        inside(c, /^AlternateContent$/) &&
        /absPath/.test(
          c.xml.slice(
            c.xml.lastIndexOf('<mc:AlternateContent', c.at),
            c.xml.indexOf('</mc:AlternateContent>', c.at),
          ),
        )),
  ],
  ['the used range, which the cells say', (c) => inside(c, /^dimension$/)],
  ['a sheet’s internal number', (c) => inside(c, /^sheet$/) && c.name === 'sheetId'],
  [
    'how many a list holds, which the list says',
    (c) => c.how === 'attribute' && /^(count|uniqueCount)$/.test(c.name ?? ''),
  ],
  [
    'a formula’s stored result, which the comparison computes',
    (c) => {
      if (!inside(c, /^c$/) || !(inside(c, /^v$/) || c.name === 't')) return false;
      const start = c.xml.lastIndexOf('<c ', c.at);
      const end = c.xml.indexOf('</c>', c.at);
      return start >= 0 && end > 0 && /<(?:\w+:)?f\b/.test(c.xml.slice(start, end));
    },
  ],
  [
    'a format no cell, row or column uses',
    (c, used) => {
      if (c.part !== 'xl/styles.xml') return false;
      const entry = styleEntry(c.xml, c.at);
      return !!entry && !used[entry.list]?.has(entry.index);
    },
  ],
  [
    'which parts of a cell format Excel is told to apply (it applies what the format says)',
    (c) => c.part === 'xl/styles.xml' && inside(c, /^cellXfs$/) && /^apply\w+$/.test(c.name ?? ''),
  ],
  ['how spaces are kept around text', (c) => c.name === 'xml:space'],
  [
    'how phonetic guides would show, in a string that has none',
    (c) => {
      if (c.part !== 'xl/sharedStrings.xml' || !inside(c, /^phoneticPr$/)) return false;
      const start = c.xml.lastIndexOf('<si', c.at);
      return !/<(?:\w+:)?rPh\b/.test(c.xml.slice(start, c.xml.indexOf('</si>', c.at)));
    },
  ],
  ['the thumbnail picture', (c) => /^docProps\/thumbnail\.\w+$/i.test(c.part)],
  [
    'whether a column’s width was set by hand (the width is compared)',
    (c) => inside(c, /^col$/) && /^(customWidth|bestFit)$/.test(c.name ?? ''),
  ],
  [
    'an empty cell taken out whose format says what the default format says',
    (c, used) => {
      if (c.how !== 'element' || local(c.name ?? '') !== 'c') return false;
      const tag = c.xml.slice(c.at, c.xml.indexOf('>', c.at) + 1);
      return tag.endsWith('/>') && used.plain.has(Number(/\ss="(\d+)"/.exec(tag)?.[1] ?? 0));
    },
  ],
  [
    'an empty element taken out',
    (c) =>
      c.how === 'element' &&
      // nothing in it but how many it holds
      !/\s(?!count=)\w/.test(c.xml.slice(c.at, c.xml.indexOf('>', c.at))) &&
      c.xml.slice(c.at, c.xml.indexOf('>', c.at) + 1).endsWith('/>'),
  ],
];

const engines = {
  xlsx: (bytes: Buffer) => xlsxEngine.parse(bytes),
  docx: (bytes: Buffer) => docxEngine.parse(bytes),
};

function compare(kind: Kind, a: unknown, b: unknown): { summary: string; changes: number } {
  const diff =
    kind === 'xlsx'
      ? xlsxEngine.diff(...([a, b] as Parameters<typeof xlsxEngine.diff>))
      : docxEngine.diff(...([a, b] as Parameters<typeof docxEngine.diff>));
  return { summary: diff.summary, changes: diff.counts.changes ?? 0 };
}

async function guard(kind: Kind, perFile: number, sweepSample: number) {
  const dir = `tests/fixtures/real/${kind}`;
  const names = readdirSync(dir)
    .filter((name) => isKind(name, kind))
    .toSorted();
  const random = generator(Number(process.env.GUARD_SEED ?? 1010));
  const tally: Record<string, number> = { refused: 0, named: 0 };
  const escapes: string[] = [];
  for (const [n, name] of names.entries()) {
    const bytes = readFileSync(`${dir}/${name}`);
    const before = new Set(
      validatePackage(bytes, { cells: true }).map((p) => `${p.where}|${p.message}`),
    );
    const original = await engines[kind](bytes);
    const used = kind === 'xlsx' ? await usedStyles(bytes) : {};
    const changes: Array<{ label: string; change?: Change; bytes: Buffer }> = (
      await randomChanges(bytes, Number(process.env.GUARD_PER_FILE ?? perFile), random)
    ).map((change) => ({
      label: `${change.how} ${change.part} ${change.within.join('>')}${change.name ? ` @${change.name}` : ''}`,
      change,
      bytes: change.bytes,
    }));
    if (n < sweepSample)
      for (const mutation of await mutations(bytes))
        changes.push({
          label: `sweep ${mutation.key}`,
          change: await sweepChange(bytes, mutation),
          bytes: mutation.bytes,
        });
    for (const { label, change, bytes: changedBytes } of changes) {
      let parsed: unknown;
      try {
        if (
          validatePackage(changedBytes, { cells: true }).some(
            (p) => !before.has(`${p.where}|${p.message}`),
          )
        ) {
          tally.refused++;
          continue;
        }
        parsed = await engines[kind](changedBytes);
      } catch {
        tally.refused++;
        continue;
      }
      const { summary, changes: count } = compare(kind, original, parsed);
      if (summary !== 'No changes' || count > 0) {
        tally.named++;
        continue;
      }
      const rule = change && SILENT.find(([, test]) => test(change, used))?.[0];
      if (rule) tally[rule] = (tally[rule] ?? 0) + 1;
      else escapes.push(`${name}: ${label}`);
    }
  }
  return { tally, escapes };
}

describe('a changed file is refused, compared as different, or changed only in what a named rule leaves out', () => {
  it.each([
    ['xlsx', 12, 2],
    ['docx', 12, 2],
  ] as const)(
    '%s',
    async (kind, perFile, sweepSample) => {
      const { tally, escapes } = await guard(kind, perFile, sweepSample);
      console.log(`${kind}: ${JSON.stringify(tally)}`);
      expect(escapes).toEqual([]);
      expect(tally.named).toBeGreaterThan(0);
    },
    600_000,
  );
});

/**
 * Column definitions past the last cell (round 11): ExcelJS reads a copy with
 * column spans clipped to the cells' reach, so a width there compared as no
 * change. Each real workbook's first sheet part gets one column past every
 * cell and every column definition, once per setting; each changed file is
 * refused or compared as different.
 */
const COLUMN_SETTINGS = {
  width: 'width="33" customWidth="1"',
  hidden: 'width="9" hidden="1"',
  style: 'width="9" style="1"',
  outline: 'width="9" outlineLevel="1"',
};

async function columnPastTheCells(
  bytes: Buffer,
  settings: string,
): Promise<{ changed: Buffer } | undefined> {
  const zip = await JSZip.loadAsync(bytes);
  const part = 'xl/worksheets/sheet1.xml';
  const xml = await zip.file(part)?.async('string');
  if (!xml) return undefined;
  const styles = (await zip.file('xl/styles.xml')?.async('string')) ?? '';
  const xfs = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(styles)?.[1] ?? '';
  if (settings.includes('style=') && (xfs.match(/<xf\b/g) ?? []).length < 2) return undefined;
  const letters = [...xml.matchAll(/<c\b[^>]*\br="([A-Z]+)\d+"/g)].map((m) =>
    [...m[1]].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0),
  );
  const maxes = [...xml.matchAll(/<col\b[^>]*\bmax="(\d+)"/g)].map((m) => Number(m[1]));
  const column = Math.max(0, ...letters, ...maxes) + 2;
  if (column > 16384) return undefined;
  const col = `<col min="${column}" max="${column}" ${settings}/>`;
  const next = xml.includes('</cols>')
    ? xml.replace('</cols>', `${col}</cols>`)
    : xml.replace(/<sheetData\b/, `<cols>${col}</cols><sheetData`);
  if (next === xml) return undefined;
  zip.file(part, next);
  return { changed: await zip.generateAsync({ type: 'nodebuffer' }) };
}

describe('a column definition changed past the last cell', () => {
  it('is refused or compared as different, for each setting', { timeout: 600_000 }, async () => {
    const dir = 'tests/fixtures/real/xlsx';
    const silent: string[] = [];
    let tried = 0;
    for (const name of readdirSync(dir)
      .filter((file) => isKind(file, 'xlsx'))
      .toSorted()) {
      const bytes = readFileSync(`${dir}/${name}`);
      const before = new Set(
        validatePackage(bytes, { cells: true }).map((p) => `${p.where}|${p.message}`),
      );
      const original = await engines.xlsx(bytes);
      for (const [setting, attributes] of Object.entries(COLUMN_SETTINGS)) {
        const mutation = await columnPastTheCells(bytes, attributes);
        if (!mutation) continue;
        tried++;
        const refused = validatePackage(mutation.changed, { cells: true }).some(
          (p) => !before.has(`${p.where}|${p.message}`),
        );
        if (refused) continue;
        const { summary, changes } = compare(
          'xlsx',
          original,
          await engines.xlsx(mutation.changed),
        );
        if (summary === 'No changes' && changes === 0) silent.push(`${name}: ${setting}`);
      }
    }
    expect(silent).toEqual([]);
    expect(tried).toBeGreaterThan(50);
  });
});
