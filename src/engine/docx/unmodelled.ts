/**
 * Everything a document holds that the engine does not model, merged three
 * ways part by part (the Word counterpart of xlsx/unmodelled.ts): style
 * definitions, document settings (editing restrictions, tracked changes
 * switched on), numbering definitions, the theme and fonts, the document's
 * properties, custom XML, pictures and embedded files as files.
 *
 * The writer writes the body, headers, footers and notes from the model,
 * into Main's package; every other part is Main's, or what the writer
 * carried into it. For each:
 *  - only Main changed it, or neither, or both alike: the result keeps what
 *    the writer wrote;
 *  - only the draft changed it: the result has the draft's, when the writer
 *    left Main's part as it was (styles: when every style the written part
 *    defines is one the draft's defines, so a style the writer carried is
 *    not lost), the part is not anchored in the body (comments are), and
 *    what it links to is the same on both sides; otherwise it is named;
 *  - both changed it, differently: it is named, with Main's kept.
 * Comments are merged comment by comment (comments-merge.ts).
 * Notes, headers and footers the writer writes from their text: a draft's
 * change beyond the text (formatting, a note's separator) is carried, the
 * draft's part taken whole, when Main left the part as it was and what it
 * links to is the same; otherwise it is named.
 * What is named goes into the write's `lost` list.
 *
 * Parts are compared as XML in a canonical form, what every save changes
 * left out: revision ids and proofing state in the settings, the time,
 * author and revision of the last save in the core properties, and the
 * statistics Word counts in the application properties.
 */
import { createHash } from 'node:crypto';
import { attributesOf } from '../common/xml';
import { isInternalTarget } from '../common/relationships';
import type { Package } from '../common/archive';
import { canonicalXml } from '../common/canonical-xml';
import { withoutSavedNoise } from '../common/saved-noise';
import { isOnlyStamp, withoutStamp, withoutStampProperties } from '../xlsx/stamp-noise';
import type { Limits } from '../common/limits';
import { COMMENT_PARTS, mergeComments } from './comments-merge';
import { SECTION } from './page-setup';
import { readDocument } from './parse';
import { LIST_USERS, mergeKeyedPart, withUsedDefinitions } from './keyed-parts';

const STYLES_PART = 'word/styles.xml';
const NUMBERING_PART = 'word/numbering.xml';

/** Parts the writer writes from the model, or that are written afresh. */
const WRITTEN =
  /^(\[Content_Types\]\.xml|.*\.rels|word\/document\.xml|word\/(header|footer)\d*\.xml|word\/(footnotes|endnotes)\.xml)$/i;

/**
 * Parts the writer writes from the model's text: notes, headers and footers.
 * What the model does not hold of them (formatting, the separators of notes)
 * is merged here as the rest is, judged on their shape: the part with its
 * text left out, note by note.
 */
const TEXT_PARTS = /^word\/(footnotes|endnotes|header\d*|footer\d*)\.xml$/i;

/** Parts anchored in the body: one carried without the body's anchors would point nowhere. */
const ANCHORED = /^word\/(comments[^/]*|people)\.xml$/i;

/** What a part is, as a person would call it. */
function partName(name: string): string {
  const known: Array<[RegExp, string]> = [
    [/^word\/styles\.xml$/i, 'the style definitions'],
    [/^word\/stylesWithEffects\.xml$/i, 'the style definitions (with effects)'],
    [/^word\/settings\.xml$/i, 'the document settings (editing restrictions, tracked changes)'],
    [/^word\/numbering\.xml$/i, 'the numbering definitions'],
    [/^word\/theme\//i, 'the theme'],
    [/^word\/fontTable\.xml$/i, 'the font table'],
    [/^word\/webSettings\.xml$/i, 'the web settings'],
    [/^docProps\/core\.xml$/i, 'the document properties (title, subject, keywords)'],
    [/^docProps\/app\.xml$/i, 'the document properties (company, manager, template)'],
    [/^docProps\/custom\.xml$/i, 'the custom document properties'],
    [/^customXml\//i, 'custom XML data'],
    [/^word\/comments/i, 'the comments'],
    [/^word\/footnotes\.xml$/i, 'the footnotes beyond their text (formatting, separators)'],
    [/^word\/endnotes\.xml$/i, 'the endnotes beyond their text (formatting, separators)'],
    [/^word\/header/i, 'a header beyond its text (formatting, layout)'],
    [/^word\/footer/i, 'a footer beyond its text (formatting, layout)'],
    [/^word\/media\//i, 'a picture'],
    [/^word\/embeddings\//i, 'an embedded file'],
    [/^word\/glossary\//i, 'the building blocks (glossary)'],
  ];
  const what = known.find(([pattern]) => pattern.test(name))?.[1] ?? 'the part';
  return `${what} (${name})`;
}

const UTF8 = new TextDecoder('utf-8');
const hashOf = (bytes: Uint8Array): string => createHash('sha256').update(bytes).digest('hex');

/**
 * A part's content, what every save changes left out, and the app's stamp on
 * a copy it gave out: a part holding only the stamp reads as no part.
 */
function keyOf(pkg: Package, name: string): string | undefined {
  const bytes = pkg.content(name);
  if (!bytes) return undefined;
  if (!/\.xml$/i.test(name)) return hashOf(bytes);
  const text = withoutStampProperties(
    name,
    withoutSavedNoise(name, UTF8.decode(bytes).replace(/^\uFEFF/, '')),
  );
  return isOnlyStamp(name, text) ? undefined : canonicalXml(text);
}

/**
 * A part's key without when the file was first saved either, which a program
 * writing a file anew sets to that moment: a draft that changed only that
 * changed nothing to keep where Main changed the part too.
 */
function keyWithoutCreated(pkg: Package, name: string): string | undefined {
  const bytes = pkg.content(name);
  if (!bytes || !/\.xml$/i.test(name)) return undefined;
  return canonicalXml(
    withoutStamp(name, withoutSavedNoise(name, UTF8.decode(bytes).replace(/^\uFEFF/, ''))),
  );
}

/**
 * A text part's shape: its canonical XML with the text left out and revision
 * ids dropped, note by note for notes (keyed by id), whole otherwise.
 */
function shapeOf(pkg: Package, name: string): Map<string, string> | undefined {
  const bytes = pkg.content(name);
  if (!bytes) return undefined;
  const xml = canonicalXml(
    UTF8.decode(bytes)
      .replace(/^\uFEFF/, '')
      .replace(/(<w:t\b[^>]*>)[^<]*(<\/w:t>)/g, '$1$2')
      .replace(/\s(?:w|w14):(?:rsid\w*|paraId|textId)="[^"]*"/g, ''),
  );
  const notes = [...xml.matchAll(/<(footnote|endnote)\b[^>]*?\sid=(-?\d+)[^>]*>[\s\S]*?<\/\1>/g)];
  if (!notes.length) return new Map([['', xml]]);
  return new Map(notes.map((note) => [note[2], note[0]]));
}

/** The ids of the notes no reader sees (separators), which the model does not hold. */
const typed = (shapes: Map<string, string>): string =>
  [...shapes]
    .filter(([, shape]) => / type=/.test(shape.slice(0, shape.indexOf('>'))))
    .map(([id]) => id)
    .toSorted()
    .join(' ');

/** Whether the draft changed a text part's shape: a note both hold, or the part as a whole. */
function shapeChanged(base: Package, draft: Package, name: string): boolean {
  const [b, d] = [shapeOf(base, name), shapeOf(draft, name)];
  if (!b || !d) return false;
  for (const [id, shape] of d) if (b.has(id) && b.get(id) !== shape) return true;
  // a separator note removed or added: the model holds only notes a reader sees
  if (typed(b) !== typed(d)) return true;
  // a note written twice under one id
  const count = (pkg: Package): string =>
    [
      ...UTF8.decode(pkg.content(name) ?? new Uint8Array()).matchAll(
        /<w:(?:footnote|endnote)\b[^>]*\bw:id="(-?\d+)"/g,
      ),
    ]
      .map((match) => match[1])
      .toSorted()
      .join(' ');
  return (
    count(base) !== count(draft) && b.size === d.size && [...d.keys()].every((id) => b.has(id))
  );
}

/** A part's relationships to other parts, as a set of type and target. */
function linksOf(pkg: Package, name: string): string {
  const slash = name.lastIndexOf('/');
  const rels = pkg.content(`${name.slice(0, slash)}/_rels/${name.slice(slash + 1)}.rels`);
  if (!rels) return '';
  return [...UTF8.decode(rels).matchAll(/<(?:\w+:)?Relationship\b[^>]*>/g)]
    .map((match) => match[0].replace(/\sId="[^"]*"/, ''))
    .toSorted()
    .join('\n');
}

/** The style ids a styles part defines. */
const styleIds = (pkg: Package, name: string): Set<string> =>
  new Set(
    [
      ...UTF8.decode(pkg.content(name) ?? new Uint8Array()).matchAll(
        /<w:style\b[^>]*\bw:styleId="([^"]*)"/g,
      ),
    ].map((match) => match[1]),
  );

/** Parts merged item by item when both sides changed them. */
const KEYED = /^word\/(styles|numbering)\.xml$/i;

const DOCUMENT = 'word/document.xml';
const DOCUMENT_RELS = 'word/_rels/document.xml.rels';

/** The document's last section properties, those of the body: as written, and as compared. */
function bodySection(pkg: Package): { xml: string; shape: string } | undefined {
  const text = UTF8.decode(pkg.content(DOCUMENT) ?? new Uint8Array());
  const end = text.lastIndexOf('</w:body>');
  const sections = [...text.slice(0, end < 0 ? undefined : end).matchAll(SECTION)];
  const last = sections.at(-1);
  if (!last) return undefined;
  // a section inside a paragraph's properties is that paragraph's (merge.ts), not the body's
  const after = text.slice((last.index ?? 0) + last[0].length, end < 0 ? undefined : end);
  if (!/^\s*$/.test(after)) return undefined;
  return {
    xml: last[0],
    shape: canonicalXml(
      last[0]
        .replace(/<w:(header|footer)Reference\b[^>]*\/>/g, '')
        .replace(/\sw:rsid\w*="[^"]*"/g, ''),
    ),
  };
}

/**
 * The written document with the draft's last section properties, when only
 * the draft changed them; named when Main did too. The header and footer
 * references stay the written document's: the headers merge on their own.
 */
function documentWithDraftSection(
  base: Package,
  main: Package,
  draft: Package,
  result: Package,
  lost: string[],
  carried: string[],
): string | undefined {
  const [b, m, d, r] = [base, main, draft, result].map(bodySection);
  if (!b || !d || !m || !r || d.shape === b.shape || d.shape === m.shape) return undefined;
  const what = 'the page setup of the last section (page size, margins, columns)';
  if (m.shape !== b.shape) {
    lost.push(`The draft’s change to ${what}, which Main also changed: Main’s is kept.`);
    return undefined;
  }
  const references = r.xml.match(/<w:(header|footer)Reference\b[^>]*\/>/g) ?? [];
  const own = d.xml.replace(/<w:(header|footer)Reference\b[^>]*\/>/g, '');
  const open = /^<w:sectPr\b[^>]*?>/.exec(own);
  const section = open
    ? `${open[0]}${references.join('')}${own.slice(open[0].length)}`
    : own.replace(/\/>$/, `>${references.join('')}</w:sectPr>`);
  const text = UTF8.decode(result.content(DOCUMENT) ?? new Uint8Array());
  const at = text.lastIndexOf(r.xml);
  carried.push(what);
  return text.slice(0, at) + section + text.slice(at + r.xml.length);
}

/** The document's links to places outside it, by id: type and target. */
function outsideTargets(pkg: Package): Map<string, { type: string; target: string }> {
  const out = new Map<string, { type: string; target: string }>();
  const text = UTF8.decode(pkg.content(DOCUMENT_RELS) ?? new Uint8Array());
  for (const match of text.matchAll(/<(?:\w+:)?Relationship\b[^>]*>/g)) {
    if (isInternalTarget(attributesOf(match[0]).TargetMode)) continue;
    const id = /\sId="([^"]*)"/.exec(match[0])?.[1];
    const type = /\sType="([^"]*)"/.exec(match[0])?.[1] ?? '';
    const target = /\sTarget="([^"]*)"/.exec(match[0])?.[1] ?? '';
    if (id) out.set(id, { type, target });
  }
  return out;
}

/**
 * The written document's relationships with the draft's outside targets (a
 * link's address), where only the draft changed one and the written document
 * holds the same link; named when Main changed it too.
 */
function withDraftTargets(
  base: Package,
  main: Package,
  draft: Package,
  result: Package,
  lost: string[],
  carried: string[],
): string | undefined {
  const [b, m, d, r] = [base, main, draft, result].map(outsideTargets);
  let text = UTF8.decode(result.content(DOCUMENT_RELS) ?? new Uint8Array());
  let changed = false;
  for (const [id, was] of b) {
    const now = d.get(id);
    const kept = m.get(id);
    if (!now || !kept || now.type !== was.type || now.target === was.target) continue;
    if (kept.target !== was.target) {
      if (kept.target !== now.target)
        lost.push(
          `The draft’s change to where a link points (${now.target}), which Main also changed: Main’s is kept.`,
        );
      continue;
    }
    const written = r.get(id);
    if (!written || written.type !== was.type || written.target !== was.target) continue;
    text = text.replace(
      new RegExp(
        `(<(?:\\w+:)?Relationship\\b[^>]*\\sId="${id}"[^>]*\\sTarget=")[^"]*(")|(<(?:\\w+:)?Relationship\\b[^>]*\\sTarget=")[^"]*("[^>]*\\sId="${id}")`,
      ),
      (_, a, z, c, y) => (a ? `${a}${now.target}${z}` : `${c}${now.target}${y}`),
    );
    carried.push(`where a link points (${now.target})`);
    changed = true;
  }
  return changed ? text : undefined;
}

export interface DocxPartsOutcome {
  buffer: Buffer;
  /** the draft's changes the result does not hold, each saying which side was kept */
  lost: string[];
  /** the draft's changes carried into the result */
  carried: string[];
}

/** The written document with the draft's changes to what the engine does not model carried, or named. */
/**
 * The bookmark names a body holds, sorted, as one text. Word's own `_GoBack`
 * (where the cursor was at the last save) moves on every save and is no change.
 */
function bookmarksOf(xml: string): string {
  return [...xml.matchAll(/<w:bookmarkStart\b[^>]*\bw:name="([^"]*)"/g)]
    .map((match) => match[1])
    .filter((name) => name !== '_GoBack')
    .toSorted()
    .join('\u0000');
}

export async function mergeDocxParts(input: {
  base: Buffer;
  main: Buffer;
  draft: Buffer;
  written: Buffer;
  limits: Limits;
}): Promise<DocxPartsOutcome> {
  const { limits } = input;
  const [base, main, draft, result] = [input.base, input.main, input.draft, input.written].map(
    (bytes) => readDocument(bytes, limits),
  );
  const lost: string[] = [];
  const carried: string[] = [];
  const zip = result.jszip();
  let changed = false;
  const names = new Set([...base.names, ...main.names, ...draft.names]);
  for (const name of [...names].toSorted()) {
    if (TEXT_PARTS.test(name)) {
      // the text is the writer's; the draft's change to the rest is carried or named here
      if (!shapeChanged(base, draft, name)) continue;
      const what = partName(name);
      if (keyOf(main, name) !== keyOf(base, name) || linksOf(main, name) !== linksOf(draft, name)) {
        lost.push(
          `The draft’s change to ${what} is not in the merged document, as Main also changed it: Main’s is kept, with the draft’s text.`,
        );
        continue;
      }
      const bytes = draft.content(name);
      if (!bytes || !result.has(name)) continue;
      zip.file(name, bytes);
      carried.push(what);
      changed = true;
      continue;
    }
    // comments: merged comment by comment (comments-merge.ts)
    if (name.endsWith('/') || WRITTEN.test(name) || COMMENT_PARTS.test(name)) continue;
    const [b, m, d] = [keyOf(base, name), keyOf(main, name), keyOf(draft, name)];
    if (d === b || d === m) continue;
    const what = partName(name);
    // styles and lists both sides changed: item by item (keyed-parts.ts)
    if (m !== b && KEYED.test(name) && b !== undefined && m !== undefined && d !== undefined) {
      const text = (pkg: Package): string => UTF8.decode(pkg.content(name) ?? new Uint8Array());
      const keyed = result.has(name)
        ? mergeKeyedPart(name, {
            base: text(base),
            main: text(main),
            draft: text(draft),
            result: text(result),
          })
        : null;
      if (keyed) {
        lost.push(...keyed.lost.map((sentence) => `${sentence.slice(0, -1)} (${name}).`));
        if (keyed.xml !== undefined) {
          zip.file(name, keyed.xml);
          carried.push(...keyed.carried.map((item) => `${item} (${name})`));
          changed = true;
        }
        continue;
      }
    }
    if (m !== b && m !== undefined && d !== undefined) {
      const draftOwn = keyWithoutCreated(draft, name);
      if (
        draftOwn !== undefined &&
        (draftOwn === keyWithoutCreated(main, name) || draftOwn === keyWithoutCreated(base, name))
      )
        continue;
    }
    if (m !== b) {
      lost.push(`The draft’s change to ${what}, which Main also changed: Main’s is kept.`);
      continue;
    }
    if (m === undefined || d === undefined) {
      lost.push(
        d === undefined
          ? `The draft removed ${what}: Main’s is kept, as removing a part is not merged.`
          : `The draft added ${what}: it is not in the merged document, as adding a part is not merged.`,
      );
      continue;
    }
    const written = keyOf(result, name);
    const styles = /^word\/styles(WithEffects)?\.xml$/i.test(name);
    const why = ANCHORED.test(name)
      ? 'it is anchored in paragraphs the engine does not merge it with'
      : linksOf(main, name) !== linksOf(draft, name)
        ? 'what it links to differs between the two'
        : written === undefined
          ? 'the merged document does not have it'
          : written !== m &&
              !(styles && [...styleIds(result, name)].every((id) => styleIds(draft, name).has(id)))
            ? 'the merge changed Main’s to carry what the merged paragraphs use'
            : null;
    if (why) {
      lost.push(
        `The draft’s change to ${what} is not in the merged document (${why}): Main’s is kept.`,
      );
      continue;
    }
    const bytes = draft.content(name);
    if (!bytes) continue;
    // the draft's own stamp is its copy's, not a change: never carried (the thirteenth review, F)
    zip.file(
      name,
      /^docProps\/custom\.xml$/i.test(name)
        ? withoutStampProperties(name, UTF8.decode(bytes).replace(/^\uFEFF/, ''))
        : bytes,
    );
    carried.push(what);
    changed = true;
  }
  // the document's last section (page size, margins, columns), and where its links point outside it
  const documentXml = documentWithDraftSection(base, main, draft, result, lost, carried);
  if (documentXml !== undefined) {
    zip.file(DOCUMENT, documentXml);
    changed = true;
  }
  // bookmarks: the body's merge carries those in the paragraphs it takes from the draft; one the
  // draft renamed, added or removed in a paragraph it did not otherwise change is not carried
  const marks = [base, main, draft, result].map((pkg) =>
    bookmarksOf(UTF8.decode(pkg.content(DOCUMENT) ?? new Uint8Array())),
  );
  if (marks[2] !== marks[0] && marks[1] === marks[0] && marks[3] === marks[1])
    lost.push(
      'The draft’s change to the document’s bookmarks (a name a cross-reference or a field uses) is not in the merged document: Main’s are kept.',
    );
  let rels = withDraftTargets(base, main, draft, result, lost, carried);
  const comments = mergeComments({
    base,
    main,
    draft,
    result,
    rels: rels ?? UTF8.decode(result.content(DOCUMENT_RELS) ?? new Uint8Array()),
    lost,
    carried,
  });
  for (const [name, text] of comments.parts) {
    zip.file(name, text);
    changed = true;
  }
  // use beats deletion: what the written document uses is defined in it (keyed-parts.ts)
  const partText = async (name: string): Promise<string | undefined> =>
    zip.file(name)?.async('string');
  const usedBy = (
    await Promise.all(
      Object.keys(zip.files)
        .filter((name) => LIST_USERS.test(name) && !KEYED.test(name))
        .map((name) => partText(name)),
    )
  ).filter((text): text is string => text !== undefined);
  const sideText = (pkg: Package, name: string) =>
    pkg.has(name) ? UTF8.decode(pkg.content(name) ?? new Uint8Array()) : undefined;
  const used = withUsedDefinitions(
    {
      uses: usedBy,
      styles: await partText(STYLES_PART),
      numbering: await partText(NUMBERING_PART),
    },
    [draft, base, main].map((pkg) => ({
      styles: sideText(pkg, STYLES_PART),
      numbering: sideText(pkg, NUMBERING_PART),
    })),
    {
      base: { styles: sideText(base, STYLES_PART), numbering: sideText(base, NUMBERING_PART) },
      removers: (
        [
          ['The draft', draft],
          ['Main', main],
        ] as const
      ).map(([name, pkg]) => ({
        name,
        uses: pkg.names
          .filter((part) => LIST_USERS.test(part) && !KEYED.test(part))
          .map((part) => sideText(pkg, part) ?? ''),
        styles: sideText(pkg, STYLES_PART),
        numbering: sideText(pkg, NUMBERING_PART),
      })),
    },
  );
  lost.push(...used.lost);
  carried.push(...used.carried);
  if (used.styles !== undefined) zip.file(STYLES_PART, used.styles);
  if (used.numbering !== undefined) zip.file(NUMBERING_PART, used.numbering);
  if (used.styles !== undefined || used.numbering !== undefined) changed = true;
  if (comments.rels !== undefined) rels = comments.rels;
  if (comments.contentTypes !== undefined) zip.file('[Content_Types].xml', comments.contentTypes);
  if (rels !== undefined) {
    zip.file(DOCUMENT_RELS, rels);
    changed = true;
  }
  return { buffer: changed ? await result.write(zip) : input.written, lost, carried };
}
