/**
 * The styles part's lists (number formats, fonts, fills, borders, named
 * cell styles' formats, cell formats) as the draft changed them: carried or
 * named, never silent. A font no cell uses (a character set changed, say)
 * was dropped, because the merge left the lists to the cells that use them.
 * The guard changes a random attribute or child of a random item of a
 * random list, in real files, both ways round.
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { canonicalXml } from '../../src/engine/common/canonical-xml';
import { diffWorkbooks } from '../../src/engine/xlsx/diff';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { mutations, sweepOne, workbookEdits, type Mutation } from './builders/sweep';

const REAL = join(__dirname, '../fixtures/real/xlsx');
const STYLES = 'xl/styles.xml';
const LISTS = [
  ['numFmts', 'numFmt'],
  ['fonts', 'font'],
  ['fills', 'fill'],
  ['borders', 'border'],
  ['cellStyleXfs', 'xf'],
  ['cellXfs', 'xf'],
] as const;

/** A small seeded generator, so a failure names a mutation that can be made again. */
function random(seed: number): () => number {
  let state = seed;
  return () => {
    state = (state + 0x6d2b79f5) | 0;
    let t = Math.imul(state ^ (state >>> 15), 1 | state);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

/** One change to one item of a styles list, or null when the item has nothing to change. */
function mutateItem(item: string, next: () => number): { text: string; what: string } | null {
  const elements = [...item.matchAll(/<(\w+)\b([^<>]*?)(\/?)>/g)];
  const element = elements[Math.floor(next() * elements.length)];
  if (!element) return null;
  const [whole, tag, attributes, closed] = element;
  const at = element.index;
  const choice = Math.floor(next() * 3);
  const isChild = at > 0 && closed === '/';
  if (choice === 1 && isChild)
    return { text: item.slice(0, at) + item.slice(at + whole.length), what: `${tag} removed` };
  if (choice === 2 && isChild)
    return {
      text: item.slice(0, at) + whole + whole + item.slice(at + whole.length),
      what: `${tag} doubled`,
    };
  const pairs = [...attributes.matchAll(/(\w+)="([^"]*)"/g)];
  const pair = pairs[Math.floor(next() * pairs.length)];
  if (!pair) return null;
  const [written, name, value] = pair;
  const changed = /^\d+$/.test(value)
    ? String(Number(value) + 1)
    : /^[0-9A-F]{8}$/i.test(value)
      ? value.replace(/.$/, (last) => (last === '0' ? '1' : '0'))
      : `${value}x`;
  const newAttributes = attributes.replace(written, `${name}="${changed}"`);
  return {
    text: item.slice(0, at) + `<${tag}${newAttributes}${closed}>` + item.slice(at + whole.length),
    what: `${tag} ${name}=${changed}`,
  };
}

/** A random mutation: the list, and the item as the mutation leaves it. */
interface ListMutation extends Mutation {
  list: string;
  item: string;
}

/** An item as compared: a number format is matched by its code, as the writer imports it (under the next free number). */
const comparable = (item: string): string =>
  canonicalXml(/^<numFmt\b/.test(item) ? item.replace(/\snumFmtId="\d+"/, '') : item);

const itemsOf = (xml: string, list: string, tag: string): string[] => {
  const block = new RegExp(`<${list}\\b[^>]*>[\\s\\S]*?</${list}>`).exec(xml)?.[0] ?? '';
  return [...block.matchAll(new RegExp(`<${tag}\\b[^>]*?(?:/>|>[\\s\\S]*?</${tag}>)`, 'g'))].map(
    (match) => comparable(match[0]),
  );
};

/**
 * What became of a random mutation: the sweep's outcome, except that the
 * sweep cannot see a list item carried; here it is carried when the merged
 * file's list has the item as the mutation leaves it, and nothing a person
 * sees differs from the mutated side.
 */
async function outcomeOf(base: Buffer, mutation: ListMutation, mirror: boolean): Promise<string> {
  const { outcome } = await sweepOne('xlsx', base, mutation, mirror);
  if (outcome !== 'silent') return outcome;
  const [main, draft] = mirror ? [mutation.bytes, base] : [base, mutation.bytes];
  const [b, m, d] = await Promise.all([parseXlsx(base), parseXlsx(main), parseXlsx(draft)]);
  const written = await xlsxEngine.merge(b, m, d, {}).write({ base, main, branch: draft });
  const xml = (await (await JSZip.loadAsync(written.buffer)).file(STYLES)?.async('string')) ?? '';
  const read = await parseXlsx(written.buffer);
  const unseen = workbookEdits(diffWorkbooks(await parseXlsx(mutation.bytes), read));
  const tag = mutation.element;
  return !unseen.length && itemsOf(xml, mutation.list, tag).includes(mutation.item)
    ? 'carried'
    : 'silent';
}

async function randomMutations(base: Buffer, seed: number, count: number): Promise<ListMutation[]> {
  const next = random(seed);
  const zip = await JSZip.loadAsync(base);
  const xml = (await zip.file(STYLES)?.async('string')) ?? '';
  const out: ListMutation[] = [];
  for (let tries = 0; out.length < count && tries < count * 20; tries++) {
    const [list, tag] = LISTS[Math.floor(next() * LISTS.length)] ?? LISTS[0];
    const block = new RegExp(`<${list}\\b[^>]*>[\\s\\S]*?</${list}>`).exec(xml);
    if (!block) continue;
    const items = [
      ...block[0].matchAll(new RegExp(`<${tag}\\b[^>]*?(?:/>|>[\\s\\S]*?</${tag}>)`, 'g')),
    ];
    const index = Math.floor(next() * items.length);
    const item = items[index];
    if (!item) continue;
    const mutated = mutateItem(item[0], next);
    if (!mutated || mutated.text === item[0]) continue;
    const at = block.index + item.index;
    const text = xml.slice(0, at) + mutated.text + xml.slice(at + item[0].length);
    const copy = await JSZip.loadAsync(base);
    copy.file(STYLES, text);
    out.push({
      key: `${list}[${index}] ${mutated.what}`,
      part: STYLES,
      element: tag,
      list,
      item: comparable(mutated.text),
      bytes: await copy.generateAsync({ type: 'nodebuffer' }),
    });
  }
  return out;
}

describe('a change to a font no cell uses', () => {
  it.each(['shared_formulas.xlsx', 'WithVariousData.xlsx'])(
    '%s: each character-set change is carried or named, both ways',
    async (name) => {
      const base = readFileSync(join(REAL, name));
      const silent: string[] = [];
      const charset = (await mutations(base)).filter((m) => m.key.includes('charset'));
      expect(charset.length).toBeGreaterThan(0);
      for (const mutation of charset)
        for (const mirror of [false, true]) {
          const { outcome } = await sweepOne('xlsx', base, mutation, mirror);
          if (outcome === 'silent') silent.push(`${mirror ? 'Main' : 'draft'}: ${mutation.key}`);
        }
      expect(silent).toEqual([]);
    },
    120_000,
  );
});

describe('a random change to a random item of a styles list', () => {
  it.each([
    ['shared_formulas.xlsx', 11],
    ['WithVariousData.xlsx', 12],
    ['Formatting.xlsx', 13],
    ['simple-monthly-budget.xlsx', 14],
  ] as const)(
    '%s (seed %i): carried or named, never silent',
    async (name, seed) => {
      const base = readFileSync(join(REAL, name));
      const tried = await randomMutations(base, seed, 12);
      expect(tried.length).toBeGreaterThan(6);
      const silent: string[] = [];
      for (const mutation of tried)
        for (const mirror of [false, true])
          if ((await outcomeOf(base, mutation, mirror)) === 'silent')
            silent.push(`${mirror ? 'Main' : 'draft'}: ${mutation.key}`);
      expect(silent).toEqual([]);
    },
    240_000,
  );
});
