/**
 * The switches that decide which header and footer a page shows, merged
 * three ways as switches of their own: "different first page" (w:titlePg, in
 * each section's properties) and "different odd and even pages"
 * (w:evenAndOddHeaders, in word/settings.xml). A side that turned one on or
 * off wins; both sides can only agree, as a switch has two states. Without
 * them a first-page or even-page header one side added would not show, and
 * one it removed would leave a blank header in its place.
 *
 * Sections are matched by their place in the document, as headers and
 * footers are; when the versions do not have the same number of sections
 * the first-page switches are left as written.
 */
import type JSZip from 'jszip';
import type { Package } from '../common/archive';
import type { Limits } from '../common/limits';
import { documentRelationships } from './items';
import { DOCUMENT_PART } from './size-check';

/** A section's properties, up to their end (or, where they hold a tracked change, that change's own). */
export const SECTION = /<w:sectPr\b[^>]*?(?:\/>|>[\s\S]*?<\/w:sectPr>)/g;

/** The part of a section's properties that is its own: a tracked change holds the old ones. */
const ownPart = (section: string): string => section.replace(/<w:sectPrChange\b[\s\S]*$/, '');

const OFF = /\bw:val\s*=\s*["'](?:0|false|off)["']/;

/** Whether an on/off element is present and on in some XML. */
function switchedOn(xml: string, name: string): boolean {
  const found = new RegExp(`<w:${name}\\b([^>]*?)/?>`).exec(xml);
  return !!found && !OFF.test(found[1]);
}

/** Each section's first-page switch, in document order. */
function firstPageSwitches(documentXml: string): boolean[] {
  return [...documentXml.matchAll(SECTION)].map((match) =>
    switchedOn(ownPart(match[0]), 'titlePg'),
  );
}

/** Section properties come in a fixed order: these follow w:titlePg. */
const AFTER_TITLE_PAGE =
  /<w:(?:textDirection|bidi|rtlGutter|docGrid|printerSettings|sectPrChange)\b/;

function withFirstPage(section: string, on: boolean): string {
  if (on) {
    if (section.endsWith('/>') && !section.includes('</w:sectPr>'))
      return `${section.slice(0, -2)}><w:titlePg/></w:sectPr>`;
    const own = ownPart(section);
    const at = AFTER_TITLE_PAGE.exec(own)?.index ?? own.lastIndexOf('</w:sectPr>');
    const cut = at < 0 ? own.length : at;
    return `${section.slice(0, cut).replace(/<w:titlePg\b[^>]*?\/?>(?:<\/w:titlePg>)?/, '')}<w:titlePg/>${section.slice(cut)}`;
  }
  const own = ownPart(section);
  return own.replace(/<w:titlePg\b[^>]*?\/?>(?:<\/w:titlePg>)?/, '') + section.slice(own.length);
}

/** The three-way value of a switch: the side that changed it, else as it was. */
function merged(base: boolean | undefined, main: boolean, branch: boolean): boolean {
  return base === undefined || main !== base ? main : branch;
}

const SETTINGS_TYPE = /\/settings$/;

function settingsPath(pkg: Package, limits: Limits): string | undefined {
  for (const rel of documentRelationships(pkg, limits).values())
    if (!rel.external && rel.type && SETTINGS_TYPE.test(rel.type)) return rel.path;
  return undefined;
}

/** Settings come in a fixed order: these follow w:evenAndOddHeaders. */
const AFTER_EVEN_AND_ODD = new RegExp(
  `<(?:\\w+:)?(?:${[
    'bookFoldRevPrinting',
    'bookFoldPrinting',
    'bookFoldPrintingSheets',
    'drawingGridHorizontalSpacing',
    'drawingGridVerticalSpacing',
    'displayHorizontalDrawingGridEvery',
    'displayVerticalDrawingGridEvery',
    'doNotUseMarginsForDrawingGridOrigin',
    'drawingGridHorizontalOrigin',
    'drawingGridVerticalOrigin',
    'doNotShadeFormData',
    'noPunctuationKerning',
    'characterSpacingControl',
    'printTwoOnOne',
    'strictFirstAndLastChars',
    'noLineBreaksAfter',
    'noLineBreaksBefore',
    'savePreviewPicture',
    'doNotValidateAgainstSchema',
    'saveInvalidXml',
    'ignoreMixedContent',
    'alwaysShowPlaceholderText',
    'doNotDemarcateInvalidXml',
    'saveXmlDataOnly',
    'useXSLTWhenSaving',
    'saveThroughXslt',
    'showXMLTags',
    'alwaysMergeEmptyNamespace',
    'updateFields',
    'hdrShapeDefaults',
    'footnotePr',
    'endnotePr',
    'compat',
    'docVars',
    'rsids',
    'mathPr',
    'attachedSchema',
    'themeFontLang',
    'clrSchemeMapping',
    'doNotIncludeSubdocsInStats',
    'doNotAutoCompressPictures',
    'forceUpgrade',
    'captions',
    'readModeInkLockDown',
    'smartTagType',
    'schemaLibrary',
    'shapeDefaults',
    'doNotEmbedSmartTags',
    'decimalSymbol',
    'listSeparator',
  ].join('|')})\\b|</(?:\\w+:)?settings>`,
);

function withEvenAndOdd(settings: string, on: boolean): string {
  const without = settings.replace(
    /<w:evenAndOddHeaders\b[^>]*?\/?>(?:<\/w:evenAndOddHeaders>)?/,
    '',
  );
  if (!on) return without;
  const at = AFTER_EVEN_AND_ODD.exec(without)?.index;
  return at === undefined
    ? without
    : `${without.slice(0, at)}<w:evenAndOddHeaders/>${without.slice(at)}`;
}

/**
 * The merged document with its first-page switches merged three ways, and
 * Main's settings in `zip` with the odd-and-even switch merged so; what could
 * not be written is named.
 */
export function withPageSetup(
  documentXml: string,
  zip: JSZip,
  versions: { base: Package; main: Package; branch: Package },
  limits: Limits,
): { xml: string; notices: string[] } {
  const notices: string[] = [];
  const switches = {
    base: firstPageSwitches(versions.base.text(DOCUMENT_PART) ?? ''),
    main: firstPageSwitches(versions.main.text(DOCUMENT_PART) ?? ''),
    branch: firstPageSwitches(versions.branch.text(DOCUMENT_PART) ?? ''),
  };
  let xml = documentXml;
  const count = firstPageSwitches(xml).length;
  if ([switches.base, switches.main, switches.branch].every((list) => list.length === count)) {
    let n = -1;
    xml = xml.replace(SECTION, (section) => {
      n++;
      const want = merged(switches.base[n], switches.main[n], switches.branch[n]);
      return switchedOn(ownPart(section), 'titlePg') === want
        ? section
        : withFirstPage(section, want);
    });
  }
  const settingsOf = (pkg: Package): string | undefined => {
    const path = settingsPath(pkg, limits);
    return path === undefined || !pkg.parsable(path) ? undefined : pkg.text(path);
  };
  const evenAndOdd = (pkg: Package): boolean =>
    switchedOn(settingsOf(pkg) ?? '', 'evenAndOddHeaders');
  const want = merged(
    evenAndOdd(versions.base),
    evenAndOdd(versions.main),
    evenAndOdd(versions.branch),
  );
  if (want !== evenAndOdd(versions.main)) {
    const path = settingsPath(versions.main, limits);
    const settings = path === undefined ? undefined : settingsOf(versions.main);
    if (path === undefined || settings === undefined)
      notices.push(
        'The draft’s “different odd and even pages” setting is not in the merged file: Main’s document has no settings part the engine reads to hold it.',
      );
    else zip.file(path, withEvenAndOdd(settings, want));
  }
  return { xml, notices };
}
