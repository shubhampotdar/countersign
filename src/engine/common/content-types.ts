/**
 * A package's content types, read from [Content_Types].xml once rather than
 * once a part asked about (the validator and the macro check ask for every
 * part: read each time, a workbook of many sheets cost the square of them).
 */
import { attributesOf } from './xml';

interface ContentTypes {
  overrides: Map<string, string>;
  defaults: Map<string, string>;
}

/** The last few content-type texts read: one package is checked at a time. */
const read = new Map<string, ContentTypes>();
const KEPT = 4;

function contentTypes(types: string): ContentTypes {
  const known = read.get(types);
  if (known) return known;
  const out: ContentTypes = { overrides: new Map(), defaults: new Map() };
  for (const tag of types.match(/<Override\b[^>]*>/g) ?? []) {
    const { PartName, ContentType } = attributesOf(tag);
    const key = PartName?.toLowerCase();
    if (key !== undefined && ContentType !== undefined && !out.overrides.has(key))
      out.overrides.set(key, ContentType);
  }
  for (const tag of types.match(/<Default\b[^>]*>/g) ?? []) {
    const { Extension, ContentType } = attributesOf(tag);
    const key = Extension?.toLowerCase();
    if (key !== undefined && ContentType !== undefined && !out.defaults.has(key))
      out.defaults.set(key, ContentType);
  }
  read.set(types, out);
  while (read.size > KEPT) read.delete(read.keys().next().value as string);
  return out;
}

/** The content type [Content_Types].xml (`types`) gives a part: its override, else its extension's default. */
export function contentTypeOf(types: string, part: string): string | undefined {
  const { overrides, defaults } = contentTypes(types);
  return (
    overrides.get(`/${part}`.toLowerCase()) ??
    defaults.get(part.slice(part.lastIndexOf('.') + 1).toLowerCase())
  );
}
