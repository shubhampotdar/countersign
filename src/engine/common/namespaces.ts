/**
 * The namespaces of Office Open XML in both its forms (the fifteenth review,
 * 2). A package is Transitional (what Office writes by default) or Strict
 * (ISO/IEC 29500 Strict, "Strict Open XML" in Office's Save As): the same
 * parts and elements under other namespace URIs, and a few relationship
 * types spelled otherwise. The package's own namespaces (content types,
 * relationships parts, core properties) and markup compatibility are one
 * form. Every part of the engine that reads a relationship id, writes a
 * relationship or creates a part takes its namespaces from here, in the
 * form of the package it reads or writes.
 */

export type Form = 'transitional' | 'strict';

const OFFICE_DOCUMENT: Record<Form, string> = {
  transitional: 'http://schemas.openxmlformats.org/officeDocument/2006',
  strict: 'http://purl.oclc.org/ooxml/officeDocument',
};

/** The namespace of relationship ids (`r:id`, `r:embed`) and the root of relationship types. */
export const RELATIONSHIPS: Record<Form, string> = {
  transitional: `${OFFICE_DOCUMENT.transitional}/relationships`,
  strict: `${OFFICE_DOCUMENT.strict}/relationships`,
};

/** A relationships part's own namespace: one form. */
export const PACKAGE_RELATIONSHIPS = 'http://schemas.openxmlformats.org/package/2006/relationships';

export const WORD_MAIN: Record<Form, string> = {
  transitional: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  strict: 'http://purl.oclc.org/ooxml/wordprocessingml/main',
};

export const SHEET_MAIN: Record<Form, string> = {
  transitional: 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
  strict: 'http://purl.oclc.org/ooxml/spreadsheetml/main',
};

export const CUSTOM_PROPERTIES: Record<Form, string> = {
  transitional: `${OFFICE_DOCUMENT.transitional}/custom-properties`,
  strict: `${OFFICE_DOCUMENT.strict}/customProperties`,
};

export const PROPERTY_TYPES: Record<Form, string> = {
  transitional: `${OFFICE_DOCUMENT.transitional}/docPropsVTypes`,
  strict: `${OFFICE_DOCUMENT.strict}/docPropsVTypes`,
};

/** Relationship types Strict names otherwise (the rest keep their names under its root). */
const STRICT_TYPE_NAMES: Record<string, string> = {
  'custom-properties': 'customProperties',
  'extended-properties': 'extendedProperties',
};

/** Every Transitional namespace URI with its Strict counterpart, longest first (tests convert files with it). */
export const TRANSITIONAL_TO_STRICT: ReadonlyArray<readonly [string, string]> = [
  [`${RELATIONSHIPS.transitional}/custom-properties`, `${RELATIONSHIPS.strict}/customProperties`],
  [
    `${RELATIONSHIPS.transitional}/extended-properties`,
    `${RELATIONSHIPS.strict}/extendedProperties`,
  ],
  [RELATIONSHIPS.transitional, RELATIONSHIPS.strict],
  [WORD_MAIN.transitional, WORD_MAIN.strict],
  [SHEET_MAIN.transitional, SHEET_MAIN.strict],
  [CUSTOM_PROPERTIES.transitional, CUSTOM_PROPERTIES.strict],
  [
    `${OFFICE_DOCUMENT.transitional}/extended-properties`,
    `${OFFICE_DOCUMENT.strict}/extendedProperties`,
  ],
  [PROPERTY_TYPES.transitional, PROPERTY_TYPES.strict],
  [`${OFFICE_DOCUMENT.transitional}/math`, `${OFFICE_DOCUMENT.strict}/math`],
  [`${OFFICE_DOCUMENT.transitional}/bibliography`, `${OFFICE_DOCUMENT.strict}/bibliography`],
  [
    'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    'http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing',
  ],
  [
    'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
    'http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing',
  ],
  [
    'http://schemas.openxmlformats.org/drawingml/2006/chart',
    'http://purl.oclc.org/ooxml/drawingml/chart',
  ],
  [
    'http://schemas.openxmlformats.org/drawingml/2006/picture',
    'http://purl.oclc.org/ooxml/drawingml/picture',
  ],
  [
    'http://schemas.openxmlformats.org/drawingml/2006/main',
    'http://purl.oclc.org/ooxml/drawingml/main',
  ],
];

const RELATIONSHIP_NAMESPACES: ReadonlySet<string> = new Set(Object.values(RELATIONSHIPS));

/** Whether a namespace URI is the relationships namespace of either form. */
export function isRelationshipsNamespace(uri: string | null | undefined): boolean {
  return uri !== null && uri !== undefined && RELATIONSHIP_NAMESPACES.has(uri);
}

/** A relationship type of the form given: `relationshipType('strict', 'comments')`. */
export function relationshipType(form: Form, name: string): string {
  return `${RELATIONSHIPS[form]}/${form === 'strict' ? (STRICT_TYPE_NAMES[name] ?? name) : name}`;
}

/** Whether a relationship's type is the one named, in either form. */
export function isRelationshipType(type: string | undefined, name: string): boolean {
  return (
    type === relationshipType('transitional', name) || type === relationshipType('strict', name)
  );
}

/** The form of a namespace URI: Strict when it is one of Strict's. */
export function formOfNamespace(uri: string | null | undefined): Form {
  return uri?.startsWith('http://purl.oclc.org/ooxml/') ? 'strict' : 'transitional';
}

/** The form of a package from its root relationships part (`_rels/.rels`): the type of its main part's relationship. */
export function formOfRelationships(rels: string | undefined): Form {
  return rels?.includes(`${RELATIONSHIPS.strict}/officeDocument`) ? 'strict' : 'transitional';
}

/** The form of a package, from the type of its root relationship to the main part. */
export const formOfPackage = (pkg: { text(name: string): string | undefined }): Form =>
  formOfRelationships(pkg.text('_rels/.rels'));

/**
 * The prefixes a start tag (or a part's root) binds to the relationships
 * namespace of either form: `r` by custom, but any prefix is the same.
 */
export function relationshipPrefixes(xml: string): Set<string> {
  const out = new Set<string>();
  for (const match of xml.matchAll(/\bxmlns:([\w.-]+)\s*=\s*"([^"]*)"/g))
    if (isRelationshipsNamespace(match[2])) out.add(match[1]);
  return out;
}
