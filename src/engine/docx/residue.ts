/**
 * What a document's package holds that its model does not (the tenth
 * review, must 4), read with the model and compared by the diff after it:
 * the counterpart of xlsx/residue.ts. Every part is compared in a canonical
 * form, less what the model accounts for and less the noise every save
 * makes (common/saved-noise.ts, revision ids, Countersign's stamp, the
 * thumbnail):
 *
 *  - each paragraph or table: what its markup (`shape`) does not say, the
 *    code of each field, where each link points, the bytes of each picture
 *    and embedded object, the text of each comment on it; compared paragraph
 *    by paragraph as the diff aligned them;
 *  - the body's own page setup (its last section's settings);
 *  - every other part: headers, footers and notes less their text (which the
 *    model holds), and the rest whole (comments, styles, numbering, settings,
 *    properties, theme, fonts, pictures).
 */
import { createHash } from 'node:crypto';
import { isInternalTarget } from '../common/relationships';
import type { Element } from '@xmldom/xmldom';
import type { Package } from '../common/archive';
import { canonicalXml } from '../common/canonical-xml';
import { isRelationshipsNamespace } from '../common/namespaces';
import { withoutSavedNoise } from '../common/saved-noise';
import { folderOf, parseRelationships, relsPathFor, resolveTarget } from '../xlsx/package';
import { isOnlyStamp, withoutStamp } from '../xlsx/stamp-noise';
import { childElements } from './word-xml';

/** What a document's package holds beyond its model. */
export interface DocResidue {
  /** by block index: what each block holds beyond its markup, by kind (fields, links, pictures, comments) */
  blocks: Array<Record<string, string> | undefined>;
  /** the body's last section's settings, canonical, links as what they point at */
  page: string;
  /** each part but the document's own, canonical or hashed */
  parts: Record<string, string>;
}

const DOCUMENT = 'word/document.xml';
const UTF8 = new TextDecoder('utf-8');

/** A part as text for matching, not for a parser (the scan may not have read it). */
const textOf = (pkg: Package, name: string): string | undefined => {
  const bytes = pkg.content(name);
  return bytes ? UTF8.decode(bytes).replace(/^\uFEFF/, '') : undefined;
};

const hash = (bytes: Uint8Array | string): string =>
  `#${createHash('sha256').update(bytes).digest('hex').slice(0, 32)}`;

/** Revision and paragraph ids Word writes on every save. */
const WORD_NOISE = /\s(w:rsid\w*|w14:paraId|w14:textId)="[^"]*"/g;

/** Text a part's model holds: headers, footers and notes are compared less it. */
const TEXT = /(<w:(?:t|delText)\b[^>]*>)[^<]*(<\/w:(?:t|delText)>)/g;

/** Parts the model or the rest of the package accounts for, or that are noise. */
const ACCOUNTED =
  /^(\[Content_Types\]\.xml|.*\.rels|word\/document\.xml|docProps\/thumbnail\.\w+)$/i;

/** Parts whose text the model holds (headers, footers, notes): compared without it. */
const TEXT_MODELLED = /^word\/(header|footer|footnotes|endnotes)[^/]*\.xml$/i;

/** The document's relationships by id: what each points at, a part's bytes as a hash, a web address as itself. */
function targets(pkg: Package): Map<string, string> {
  const out = new Map<string, string>();
  const rels = textOf(pkg, relsPathFor(DOCUMENT));
  for (const rel of rels ? parseRelationships(rels) : []) {
    if (!isInternalTarget(rel.mode)) {
      out.set(rel.id, `external ${rel.target}`);
      continue;
    }
    const path = resolveTarget(folderOf(DOCUMENT), rel.target);
    const bytes = pkg.content(path);
    out.set(
      rel.id,
      bytes ? `${path.replace(/^.*\//, '').replace(/\d+(?=\.\w+$)/, '')} ${hash(bytes)}` : path,
    );
  }
  return out;
}

/** Each comment's content by id, canonical. */
function comments(pkg: Package): Map<string, string> {
  const out = new Map<string, string>();
  const xml = textOf(pkg, 'word/comments.xml');
  if (!xml) return out;
  for (const match of xml.matchAll(/<w:comment\b([^>]*)>[\s\S]*?<\/w:comment>/g)) {
    const id = /\sw:id="([^"]*)"/.exec(match[1])?.[1];
    if (id !== undefined) out.set(id, canonicalXml(match[0].replace(WORD_NOISE, '')));
  }
  return out;
}

/** Every element under `elements`, in document order. */
function* descendants(elements: Element[]): Generator<Element> {
  const pending = elements.toReversed();
  for (let element = pending.pop(); element; element = pending.pop()) {
    yield element;
    const children = childElements(element);
    for (let i = children.length - 1; i >= 0; i--) pending.push(children[i]);
  }
}

/** What a block holds beyond its markup, by kind; undefined when nothing. */
function blockResidue(
  group: Element[],
  links: Map<string, string>,
  notes: Map<string, string>,
): Record<string, string> | undefined {
  const found: Record<string, string[]> = {};
  const add = (kind: string, text: string): void => {
    (found[kind] ??= []).push(text);
  };
  for (const element of descendants(group)) {
    const name = element.nodeName;
    if (name === 'w:instrText') add('fields', element.textContent ?? '');
    // the text of a tracked deletion, which the model reads accepted (without it)
    if (name === 'w:delText') add('deletions', element.textContent ?? '');
    if (name === 'w:fldSimple') add('fields', element.getAttribute('w:instr') ?? '');
    // the text of a text box, which the model does not read (it says so in a notice)
    if (name === 'w:txbxContent') add('text boxes', element.textContent ?? '');
    // where a link points, and what a picture or an object holds (a header's reference is the header's part)
    const kind =
      name === 'w:hyperlink'
        ? 'links'
        : /^(a:blip|v:imagedata|o:OLEObject|w:object|v:fill|c:chart)$/.test(name)
          ? 'pictures'
          : undefined;
    if (kind) for (const id of relationshipIds(element)) add(kind, links.get(id) ?? id);
    if (name === 'w:commentReference') {
      const id = element.getAttribute('w:id') ?? '';
      add('comments', notes.get(id) ?? '');
    }
  }
  const kinds = Object.keys(found);
  if (!kinds.length) return undefined;
  return Object.fromEntries(kinds.map((kind) => [kind, hash(found[kind].join('\u0000'))]));
}

/** What an element names by relationship (id, embed, link, pict), under either form's namespace, whatever the prefix. */
function relationshipIds(element: Element): string[] {
  const out: string[] = [];
  const { attributes } = element;
  for (let k = 0; k < attributes.length; k++) {
    const attribute = attributes.item(k);
    if (
      attribute &&
      /^(id|embed|link|pict)$/.test(attribute.localName ?? '') &&
      isRelationshipsNamespace(attribute.namespaceURI) &&
      attribute.value
    )
      out.push(attribute.value);
  }
  return out;
}

/** The document's residue, read with its model from its package and body. */
export function docResidueOf(pkg: Package, body: Element, groups: Element[][]): DocResidue {
  const links = targets(pkg);
  const notes = comments(pkg);
  const blocks = groups.map((group) => blockResidue(group, links, notes));
  // the body's own section: its last child
  const sections = childElements(body).filter((element) => element.nodeName === 'w:sectPr');
  const last = sections.at(-1);
  const page = last
    ? canonicalXml(
        last
          .toString()
          .replace(WORD_NOISE, '')
          // a header's or footer's part by name alone: its content is compared as a part
          .replace(/\b([\w.-]+):id="([^"]*)"/g, (whole, prefix: string, id: string) =>
            prefix === 'w' ? whole : `r:id="${(links.get(id) ?? id).replace(/ #\w+$/, '')}"`,
          ),
      )
    : '';
  const parts: Record<string, string> = {};
  for (const name of pkg.names) {
    if (name.endsWith('/') || ACCOUNTED.test(name)) continue;
    const bytes = pkg.content(name);
    if (!bytes) continue;
    if (!/\.xml$/i.test(name)) {
      parts[name] = hash(bytes);
      continue;
    }
    let xml = withoutStamp(name, withoutSavedNoise(name, UTF8.decode(bytes))).replace(
      WORD_NOISE,
      '',
    );
    // a custom properties part holding only the stamp is as if it were not there
    if (isOnlyStamp(name, xml)) continue;
    if (TEXT_MODELLED.test(name)) xml = xml.replace(TEXT, '$1$2');
    parts[name] = hash(canonicalXml(xml));
  }
  return { blocks, page, parts };
}

/** Parts as a person calls them, by name. */
const PART_PHRASES: Array<[RegExp, string]> = [
  [/^word\/styles\.xml$/i, 'the styles'],
  [/^word\/numbering\.xml$/i, 'the numbering of lists'],
  [/^word\/comments[^/]*\.xml$/i, 'the comments'],
  [/^word\/people\.xml$/i, 'the comments’ authors'],
  [/^word\/settings\.xml$/i, 'the document settings (protection, tracking changes, compatibility)'],
  [/^word\/(header|footer)[^/]*\.xml$/i, 'the formatting or fields of headers and footers'],
  [/^word\/(footnotes|endnotes)\.xml$/i, 'the formatting of footnotes or endnotes'],
  [/^word\/media\//i, 'the pictures'],
  [/^word\/embeddings\//i, 'the embedded objects'],
  [/^word\/fontTable\.xml$/i, 'the list of fonts'],
  [/^word\/webSettings\.xml$/i, 'the web settings'],
  [/^word\/glossary\//i, 'the building blocks (quick parts)'],
  [/^word\/theme\//i, 'the theme (colours and fonts)'],
  [/^docProps\/core\.xml$/i, 'the document properties (title, subject, author, keywords)'],
  [/^docProps\/app\.xml$/i, 'the document properties (company, manager, template)'],
  [/^docProps\/custom\.xml$/i, 'the custom document properties'],
  [/^customXml\//i, 'the custom XML data'],
];

const KIND_PHRASES: Record<string, string> = {
  fields: 'the codes of fields',
  links: 'where links point',
  pictures: 'pictures or embedded objects',
  comments: 'the comments',
  'text boxes': 'the text in text boxes',
  deletions: 'the text of tracked deletions',
};

/**
 * The phrases for what two documents' packages hold differently beyond
 * their models, `pairs` saying which block of the later one each of the
 * earlier one's is. Empty when either has no residue.
 */
export function docResidueDifferences(
  a: DocResidue | undefined,
  b: DocResidue | undefined,
  pairs: Array<{ a: number; b: number }>,
  /** the tracked changes are named already (their text, or who made them), so a deletion's words need not be */
  trackedNamed = false,
): string[] {
  if (!a || !b) return [];
  const out = new Set<string>();
  const where = new Map<string, number[]>();
  for (const pair of pairs) {
    const [x, y] = [a.blocks[pair.a] ?? {}, b.blocks[pair.b] ?? {}];
    for (const kind of new Set([...Object.keys(x), ...Object.keys(y)]))
      if (x[kind] !== y[kind] && !(trackedNamed && kind === 'deletions'))
        appendTo(where, kind, pair.b + 1);
  }
  for (const [kind, blocks] of where) {
    const shown = blocks.slice(0, 3).join(', ');
    const more = blocks.length > 3 ? ` and ${blocks.length - 3} more` : '';
    out.add(
      `${KIND_PHRASES[kind] ?? kind} in paragraph${blocks.length > 1 ? 's' : ''} ${shown}${more}`,
    );
  }
  if (a.page !== b.page) out.add('the page setup (size, orientation, margins, columns)');
  for (const name of new Set([...Object.keys(a.parts), ...Object.keys(b.parts)])) {
    // a picture's bytes are named where the paragraphs show it
    if (where.has('pictures') && /^word\/(media|embeddings)\//i.test(name)) continue;
    // and a comment's text where the paragraphs it is on are
    if (where.has('comments') && /^word\/comments\.xml$/i.test(name)) continue;
    if (a.parts[name] !== b.parts[name])
      out.add(
        PART_PHRASES.find(([test]) => test.test(name))?.[1] ??
          `something else in the document (${name})`,
      );
  }
  return [...out];
}

/** Adds `value` to the list `map` holds for `key`, made on the first. */
function appendTo<K, V>(map: Map<K, V[]>, key: K, value: V): void {
  const list = map.get(key);
  if (list) list.push(value);
  else map.set(key, [value]);
}
