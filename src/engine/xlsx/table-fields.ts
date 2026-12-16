/**
 * An Excel table's names, merged field by field (the fourteenth review,
 * SHOULD 1): where both sides changed a table part and the draft changed only
 * names in it (the table's name, or a column's), each name is taken three
 * ways, the way a cell is: the side that changed it from the starting point
 * wins, and both changing it differently is not merged here. Until then the
 * part was taken whole, Main's kept, so a table the draft renamed while Main
 * renamed one of its columns kept the old table name while the formulas
 * carried the new one ("Sales[Amount] names no table").
 */
import { canonicalXml } from '../common/canonical-xml';
import { attributesOf, setAttribute } from '../common/xml';

const TABLE_TAG = /<(?:\w+:)?table\b[^>]*>/;
const COLUMN_TAG = /<(?:\w+:)?tableColumn\b[^>]*>/g;

interface TableNames {
  name?: string;
  displayName?: string;
  /** each column's name, by its id */
  columns: Map<string, string>;
}

function namesOf(xml: string): TableNames | undefined {
  const tag = TABLE_TAG.exec(xml)?.[0];
  if (!tag) return undefined;
  const table = attributesOf(tag);
  const columns = new Map<string, string>();
  for (const column of xml.match(COLUMN_TAG) ?? []) {
    const { id, name } = attributesOf(column);
    if (id !== undefined && name !== undefined) columns.set(id, name);
  }
  return { name: table.name, displayName: table.displayName, columns };
}

/** The part with its names taken out: what is left when only names differ. */
function withoutNames(xml: string): string {
  return canonicalXml(
    xml
      .replace(TABLE_TAG, (tag) =>
        setAttribute(setAttribute(tag, 'name', null), 'displayName', null),
      )
      .replace(COLUMN_TAG, (tag) => setAttribute(tag, 'name', null)),
  );
}

/** The one value three ways: undefined when both sides changed it differently. */
function three(
  base: string | undefined,
  main: string | undefined,
  draft: string | undefined,
): { value: string | undefined } | undefined {
  if (draft === base || draft === main) return { value: main };
  if (main === base) return { value: draft };
  return undefined;
}

/**
 * Main's table part as written (`written`) with the names the draft changed,
 * or null when the draft changed more than names, or changed a name Main also
 * changed differently: then the part is not merged here.
 */
export function mergeTableNames(
  base: string,
  main: string,
  draft: string,
  written: string,
): string | null {
  if (withoutNames(draft) !== withoutNames(base)) return null;
  const [b, m, d] = [namesOf(base), namesOf(main), namesOf(draft)];
  if (!b || !m || !d) return null;
  const name = three(b.name, m.name, d.name);
  const display = three(b.displayName, m.displayName, d.displayName);
  if (!name || !display) return null;
  const columns = new Map<string, string>();
  for (const [id, draftName] of d.columns) {
    const merged = three(b.columns.get(id), m.columns.get(id), draftName);
    if (!merged) return null;
    if (merged.value !== undefined && merged.value !== m.columns.get(id))
      columns.set(id, merged.value);
  }
  let out = written.replace(TABLE_TAG, (tag) => {
    let next = tag;
    if (name.value !== undefined && name.value !== m.name)
      next = setAttribute(next, 'name', name.value);
    if (display.value !== undefined && display.value !== m.displayName)
      next = setAttribute(next, 'displayName', display.value);
    return next;
  });
  out = out.replace(COLUMN_TAG, (tag) => {
    const to = columns.get(attributesOf(tag).id ?? '');
    return to === undefined ? tag : setAttribute(tag, 'name', to);
  });
  return out;
}
